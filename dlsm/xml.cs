using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Data.OleDb;
using System.Configuration;
using System.Data;
using System.IO;
using System.Windows.Forms;
using System.Xml;
using System.Xml.XPath;
using System.Globalization;
using System.Threading;
using System.IO.Ports;

namespace NewProtoBCS
{
    class xml
    {
        OleDbConnection con;
      //  string ConnectionString = "Provider=Microsoft.Jet.OLEDB.4.0;Data Source=C:\\AEWBCS\\Smart_BCS\\ESSEL\\Terra_V1.0.5\\base.mdb;Jet OLEDB:Database Password=dcdtripurary";
        string ConnectionString = ConfigurationManager.ConnectionStrings["ConnectionString"].ConnectionString;
        // string BCSConnectionString = ConfigurationManager.AppSettings["ConnectionString"];
        string[] mtrno = new string[0];
        string[] mtrtype = new string[0];
        string[] mtrname = new string[0];
        string[] RTC = new string[0];
        string[] frq = new string[0];
        string[] instkwh = new string[0];
        string[] InstantaneousLoad = new string[0];
        string[] InstantaneousPowerFactor = new string[0];
        string[] InstantaneousPowerFactorR = new string[0];
        string[] InstantaneousPowerFactorY = new string[0];
        string[] InstantaneousPowerFactorB = new string[0];
        string[] InstantaneousKvarhLead = new string[0];
        string[] InstantaneousKvarhLag = new string[0];
        string[] InstantaneousCurrent = new string[0];
        string[] InstantaneousCurrentR = new string[0];
        string[] InstantaneousCurrentY = new string[0];
        string[] InstantaneousCurrentB = new string[0];
        string[] InstantaneousVoltage = new string[0];
        string[] InstantaneousVoltageR = new string[0];
        string[] InstantaneousVoltageY = new string[0];
        string[] InstantaneousVoltageB = new string[0];
        string[] PcDownloadingDate = new string[0];
        string[] MRIID = new string[0];
        string[] MRIRTC = new string[0];
        string[] index = new string[0];
        string[] reading_dttime = new string[0];
        string[] batch = new string[0];
        string[] kwh = new string[0];
        string[] md = new string[0];
        string[] phone_no = new string[0];
        string[] mtr_serial_no = new string[0];
        string[] rev_occur = new string[0];
        string[] rev_restore = new string[0];
        string[] earth_occur = new string[0];
        string[] earth_restore = new string[0];
        string[] neu_occur = new string[0];
        string[] neu_restore = new string[0];
        string[] event_type = new string[0];
        string[] tod1kwh = new string[0];
        string[] tod2kwh = new string[0];
        string[] tod1md = new string[0];
        string[] tod2md = new string[0];
        string[] tod3kwh = new string[0];
        string[] tod4kwh = new string[0];
        string[] tod3md = new string[0];
        string[] tod4md = new string[0];
        string[] tod5kwh = new string[0];
        string[] tod6kwh = new string[0];
        string[] tod5md = new string[0];
        string[] tod6md = new string[0];
        string[] tampdate = new string[0];
        string[] tampeventc = new string[0];
        string[] tampstatus = new string[0];
        string[] tampkwh = new string[0];
        string[] tampvoltage = new string[0];
        string[] tampcuurent = new string[0];
        string[] tampvoltageR = new string[0];
        string[] tampcuurentR = new string[0];
        string[] tampind = new string[0];
        #region
        public void createstring()
        {
           // OleDbConnection c = new OleDbConnection(ConfigurationManager.AppSettings["ConnectionString"]);
            OleDbConnection c = new OleDbConnection(ConnectionString);
            c.Open();
            string SL = "select [Index] from GeneralTbl WHERE [Real Time Clock (Date and Time)]=('" + rt[0] + "') and [MeterSerialNo] = ('" + mrt[0] + "')";
           
            OleDbCommand cd = new OleDbCommand(SL, c);
         string ind = cd.ExecuteScalar().ToString(); 
            //  string SQL = "SELECT MeterSerialNo, PcDownloadingDate, Index FROM InstantaneousQty";
            string SQL = "SELECT [MeterSerialNo],[Real Time Clock (Date and Time)],[MeterDetail],[METER TYPE],[Index] FROM GeneralTbl WHERE [Real Time Clock (Date and Time)]=('" + rt[0] + "') and [MeterSerialNo] = ('" + mrt[0] + "')";
          //  string SQL = "SELECT MeterSerialNo,RTC,PcDwnldTime,MriId,MriRtc,Indx FROM GeneralTbl";
            OleDbDataAdapter da = new OleDbDataAdapter(SQL, c);
            DataTable dt = new DataTable();
            da.Fill(dt);
            string SQL1 = "SELECT DUMPTIME,Cmriid,CMRIRTC,Index FROM CMRIID WHERE [Index]=(" + ind + ")";
            //  string SQL = "SELECT MeterSerialNo,RTC,PcDwnldTime,MriId,MriRtc,Indx FROM GeneralTbl";
            OleDbDataAdapter da1 = new OleDbDataAdapter(SQL1, c);
            DataTable dt1 = new DataTable();
            da1.Fill(dt1);
          //  string SQL2 = "SELECT * FROM Instantaneousprofile";
            string SQL2 = "SELECT [Cumulative Energy kWh],[Frequency],[Signed Active Power(+I -E)],[Voltage Vr],[Voltage Vy],[Voltage Vb],[Neutral Current],[Current Ir],[Current Iy],[Current Ib],[System Power Factor(R-phase)],[System Power Factor(Y-phase)],[System Power Factor(B-phase)],[Cumulative Energy KVARH LAG],[Cumulative Energy KVARH LEAD],[Index] FROM Instantaneousprofile WHERE [Index]=(" + ind + ")";
          // // string SQL2 = "SELECT [kWh],[Frequency],[Active power],[VOLTAGE(Vr)],[VOLTAGE(Vy)],[VOLTAGE(Vb)],[CURRENT(Ir)],[CURRENCURRENT(Ib)],[SIGNED PF(R-PHASE)],[SIGNED PF(Y-PHASE)],[SIGNED PF(B-PHASE)],[Index] FROM Instantaneousprofile";
            OleDbDataAdapter da2 = new OleDbDataAdapter(SQL2, c);
            DataTable dt2 = new DataTable();
            da2.Fill(dt2);
            Array.Resize(ref mtrno, dt.Rows.Count);
            Array.Resize(ref mtrtype, dt.Rows.Count);
            Array.Resize(ref RTC, dt.Rows.Count);
            Array.Resize(ref mtrno, dt.Rows.Count);
            Array.Resize(ref mtrname, dt.Rows.Count);
            Array.Resize(ref instkwh, dt2.Rows.Count);
            Array.Resize(ref frq, dt2.Rows.Count);
            Array.Resize(ref InstantaneousLoad, dt2.Rows.Count);
            Array.Resize(ref InstantaneousVoltageR, dt2.Rows.Count);
            Array.Resize(ref InstantaneousVoltageY, dt2.Rows.Count);
            Array.Resize(ref InstantaneousVoltageB, dt2.Rows.Count);
            Array.Resize(ref InstantaneousCurrentR, dt2.Rows.Count);
            Array.Resize(ref InstantaneousCurrentY, dt2.Rows.Count);
            Array.Resize(ref InstantaneousCurrentB, dt2.Rows.Count);
            Array.Resize(ref InstantaneousPowerFactorR, dt2.Rows.Count);
            Array.Resize(ref InstantaneousPowerFactorY, dt2.Rows.Count);
            Array.Resize(ref InstantaneousPowerFactorB, dt2.Rows.Count);
            Array.Resize(ref InstantaneousPowerFactor, dt2.Rows.Count);
            Array.Resize(ref InstantaneousKvarhLead, dt2.Rows.Count);
            Array.Resize(ref InstantaneousKvarhLag, dt2.Rows.Count);
            Array.Resize(ref InstantaneousCurrent, dt2.Rows.Count);
            Array.Resize(ref InstantaneousVoltage, dt2.Rows.Count);
            Array.Resize(ref PcDownloadingDate, dt.Rows.Count);
            //Array.Resize(ref MRIID, dt.Rows.Count);
            //Array.Resize(ref MRIRTC, dt.Rows.Count);
            //Array.Resize(ref reading_dttime, dt.Rows.Count);
            Array.Resize(ref MRIID, dt1.Rows.Count);
            Array.Resize(ref MRIRTC, dt1.Rows.Count);
            Array.Resize(ref reading_dttime, dt1.Rows.Count);
            Array.Resize(ref index, dt.Rows.Count);
            //  Array.Resize(ref batch, dt.Rows.Count);
            //Array.Resize(ref kwh, 7 * dt.Rows.Count);
            //Array.Resize(ref md, 7 * dt.Rows.Count);
            //Array.Resize(ref tod1kwh, 7 * dt.Rows.Count);
            //Array.Resize(ref tod2kwh, 7 * dt.Rows.Count);
            //Array.Resize(ref tod1md, 7 * dt.Rows.Count);
            //Array.Resize(ref tod2md, 7 * dt.Rows.Count);
            //Array.Resize(ref phone_no, dt.Rows.Count);
            Array.Resize(ref mtr_serial_no, dt.Rows.Count);

            for (int i = 0; i < dt2.Rows.Count; i++)
            {
                instkwh[i] = dt2.Rows[i]["Cumulative Energy kWh"].ToString().Replace("kWh", "");
                frq[i] = dt2.Rows[i]["Frequency"].ToString().Replace("Hz", "");
                InstantaneousLoad[i] = dt2.Rows[i]["Signed Active Power(+I -E)"].ToString().Replace("kW", "");
                InstantaneousVoltageR[i] = dt2.Rows[i]["Voltage Vr"].ToString().Replace("V", "");
                InstantaneousVoltageY[i] = dt2.Rows[i]["Voltage Vy"].ToString().Replace("V", "");
                InstantaneousVoltageB[i] = dt2.Rows[i]["Voltage Vb"].ToString().Replace("V", "");
                InstantaneousCurrentR[i] = dt2.Rows[i]["Current Ir"].ToString().Replace("A", "");
                InstantaneousCurrentY[i] = dt2.Rows[i]["Current Iy"].ToString().Replace("A", "");
                InstantaneousCurrentB[i] = dt2.Rows[i]["Current Ib"].ToString().Replace("A", "");
                InstantaneousPowerFactorR[i] = dt2.Rows[i]["System Power Factor(R-phase)"].ToString();
                InstantaneousPowerFactorY[i] = dt2.Rows[i]["System Power Factor(Y-phase)"].ToString();
                InstantaneousPowerFactorB[i] = dt2.Rows[i]["System Power Factor(B-phase)"].ToString();
               // InstantaneousCurrent[i] = dt2.Rows[i][12].ToString();
               // InstantaneousVoltageR[i] = dt2.Rows[i][13].ToString();
                InstantaneousKvarhLead[i] = dt2.Rows[i]["Cumulative Energy KVARH LEAD"].ToString().Replace("kVArh", "");
                InstantaneousKvarhLag[i] = dt2.Rows[i]["Cumulative Energy KVARH LAG"].ToString().Replace("kVArh", ""); ;
            }
            for (int i = 0; i < dt.Rows.Count; i++)
            {
                mtrno[i] = dt.Rows[i][0].ToString();
                mtrtype[i]=dt.Rows[i][3].ToString();
                RTC[i] = dt.Rows[i][1].ToString();
                mtrname[i] = dt.Rows[i][2].ToString();
            }
            for (int i = 0; i < dt1.Rows.Count; i++)
            {
                PcDownloadingDate[i] = dt1.Rows[i][0].ToString();
                MRIID[i] = dt1.Rows[i][1].ToString();
                MRIRTC[i] = dt1.Rows[i][2].ToString();
                index[i] = dt1.Rows[i][3].ToString();
            }
                //SQL = "SELECT PHONE_NO, MTR_POS_DETAIL, KNO FROM Meter WHERE MTR_NO = '" + mtrno[i] + "';";
                //da = new OleDbDataAdapter(SQL, con);
                //DataTable dt1 = new DataTable();
                //da.Fill(dt1);
                //phone_no[i] = dt1.Rows[0][0].ToString();
                //mtr_serial_no[i] = dt1.Rows[0][1].ToString();
                //string kno = dt1.Rows[0][2].ToString();

                //SQL = "SELECT Batch FROM Batch WHERE KNO = '" + kno + "';";
                //OleDbCommand cmd = new OleDbCommand(SQL, con);
                //batch[i] = cmd.ExecuteScalar().ToString();
          //  }
            string f = "Present";
            string dtatt = "";
            string dtattt = "";
            for (int j = 0; j < index.Length; j++)
            {
                try
                {
                    SQL = "SELECT [Cumulative Energy kWh] FROM Billing_Profile WHERE Index = " + index[j] + "";
                    SQL = SQL + " and History = '" + f + "'";
                    OleDbCommand cmd = new OleDbCommand(SQL, c);
                    dtatt = cmd.ExecuteScalar().ToString().Replace("kWh", ""); ;
                }
                catch (Exception)
                {
                    if (dtatt == null)
                    {
                        dtatt = "";
                    }
                }
                Array.Resize(ref kwh, kwh.Length + 1);
                kwh[kwh.Length - 1] = dtatt;
                da = new OleDbDataAdapter(SQL, c);
                dt = new DataTable();
                da.Fill(dt);
                dt.NewRow();
                string dta = "";
                string dtat = "";
                for (int r = 1; r <= 6; r++)
                {
                    try
                    {
                        SQL = "select [Cumulative Energy kWh] from Billing_Profile where [Index] = " + index[j] + "";
                        SQL = SQL + " and [History] = 'H" + r + "'";
                        OleDbCommand cmd = new OleDbCommand(SQL, c);
                        dta = cmd.ExecuteScalar().ToString().Replace("kWh", ""); 
                         Array.Resize(ref kwh, kwh.Length + 1);
                         kwh[kwh.Length - 1] = dta;
                    }
                    catch(Exception)
                    {
                        if(dta==null)
                        {
                            dta="";
                        }
                    Array.Resize(ref kwh, kwh.Length + 1);
                    kwh[kwh.Length - 1] = dta;
                    }
                    da = new OleDbDataAdapter(SQL, c);
                    //dt = new DataTable();
                    da.Fill(dt);
                }
                //for (int i = 0; i < dt.Rows.Count; i++)
                //{
                   
                //    Array.Resize(ref kwh, kwh.Length + 1);
                //    kwh[kwh.Length - 1] = dt.Rows[i][0].ToString();
                //}

                //SQL = "SELECT [KVAMD(Present)], [KVAMD(1mon)], [KVAMD(2mon)], [KVAMD(3mon)], [KVAMD(4mon)], [KVAMD(5mon)], [KVAMD(6mon)] FROM KVAMD WHERE Index = " + index[j] + ";";
                //da = new OleDbDataAdapter(SQL, con);
                //dt = new DataTable();
                //da.Fill(dt);
                dta = "";
                dtat = "";
               // SQL = "SELECT [kW],[kW time] FROM Billing_Profile WHERE Index = " + index[j] + "";

               // SQL = SQL + " and [History] = '" + f + "'";
                 //   da = new OleDbDataAdapter(SQL, c);
               // dt = new DataTable();
               // da.Fill(dt);
              //  dt.NewRow();
                try
                {
                    SQL = "select [Maximum Demand - kW] from Billing_Profile where [Index] = " + index[j] + "";
                    SQL = SQL + " and [History] = '" + f + "'";
                    OleDbCommand cmd = new OleDbCommand(SQL, c);
                    dtatt = cmd.ExecuteScalar().ToString().Replace("kW","");
                    SQL = "select [MD kW -Date & Time] from Billing_Profile where [Index] = " + index[j] + "";
                    SQL = SQL + " and [History] = '" + f + "'";
                    OleDbCommand cmd1 = new OleDbCommand(SQL, c);
                    dtattt = cmd1.ExecuteScalar().ToString();
                   // Array.Resize(ref md, md.Length + 1);
                  //  md[md.Length - 1] = dtatt + "," + dtattt;
                }
                catch (Exception)
                {
                    if (dta == null && dtat == null)
                    {
                        dtatt = "";
                        dtattt = "";
                    }
                   
                }
                Array.Resize(ref md, md.Length + 1);
                md[md.Length - 1] = dtatt + "," + dtattt;
                dtatt = "";
                dtattt = "";
                for (int r = 1; r <= 6; r++)
                {
                    dta = "";
                    dtat = "";
                    try
                    {
                        SQL = "select [Maximum Demand - kW] from Billing_Profile where [Index] = " + index[j] + "";
                    SQL = SQL + " and [History] = 'H" + r + "'";
                    OleDbCommand cmd = new OleDbCommand(SQL, c);
                    dta = cmd.ExecuteScalar().ToString();
                    SQL = "select [MD kW -Date & Time] from Billing_Profile where [Index] = " + index[j] + "";
                    SQL = SQL + " and [History] = 'H" + r + "'";
                    OleDbCommand cmd1 = new OleDbCommand(SQL, c);
                    dtat = cmd1.ExecuteScalar().ToString();
                    Array.Resize(ref md, md.Length + 1);
                    md[md.Length - 1] = dta + "," + dtat;
                    }
                    catch (Exception)
                    {
                        if (dta == null && dtat == null)
                        {
                            dta = "";
                            dtat = "";
                        }
                        Array.Resize(ref md, md.Length + 1);
                        md[md.Length - 1] = dta+","+dtat;
                    }
                        da = new OleDbDataAdapter(SQL, c);
                    //dt = new DataTable();
                    da.Fill(dt);
                }
            
                dtat = "";
                dtatt = "";
                dtattt = "";
                dta = "";
               
                try
                {
                    SQL = "select [Cumulative Energy TZ1kWh] from Billing_Profile where [Index] = " + index[j] + "";
                    SQL = SQL + " and [History] = '" + f + "'";
                    OleDbCommand cmd1 = new OleDbCommand(SQL, c);
                    dta = cmd1.ExecuteScalar().ToString().Replace("kWh", ""); 
                }
                catch (Exception)
                {
                    if (dta == null)
                    {
                        dta = "";
                    }
                  
                }
                Array.Resize(ref tod1kwh, tod1kwh.Length + 1);
                tod1kwh[tod1kwh.Length - 1] = dta;
                dtat = "";
                dtatt = "";
                dtattt = "";
                dta = "";
                for (int r = 1; r <= 6; r++)
                {
                    dtat = "";
                    dtatt = "";
                    dtattt = "";
                    dta = "";
                    try
                    {
                        SQL = "select [Cumulative Energy TZ1kWh] from Billing_Profile where [Index] = " + index[j] + "";
                    SQL = SQL + " and [History] = 'H" + r + "'";
                      OleDbCommand cmd1 = new OleDbCommand(SQL, c);
                      dta = cmd1.ExecuteScalar().ToString().Replace("kWh", ""); 
                    }
                    catch (Exception)
                    {
                        if (dta == null )
                        {
                            dta = "";
                        }
                        Array.Resize(ref tod1kwh, tod1kwh.Length + 1);
                        tod1kwh[tod1kwh.Length - 1] = dta;
                    }
                    Array.Resize(ref tod1kwh, tod1kwh.Length + 1);
                    tod1kwh[tod1kwh.Length - 1] = dta;
                    da = new OleDbDataAdapter(SQL, c);
                    //dt = new DataTable();
                  //  da.Fill(dt);
                }
               
                dtat = "";
                dtatt = "";
                dtattt = "";
                dta = "";
                //SQL = "SELECT [TZ1 kwh] FROM Billing_Profile WHERE Index = " + index[j] + "";
                //SQL = SQL + " and History = '" + f + "'";
                //da = new OleDbDataAdapter(SQL, c);
                //dt = new DataTable();
                //da.Fill(dt);
                //dt.NewRow();
                try
                {
                    SQL = "select [Cumulative Energy TZ2kWh] from Billing_Profile where [Index] = " + index[j] + "";
                    SQL = SQL + " and [History] = '" + f + "'";
                    OleDbCommand cmd1 = new OleDbCommand(SQL, c);
                    dta = cmd1.ExecuteScalar().ToString().Replace("kWh", "");
                }
                catch (Exception)
                {
                    if (dta == null)
                    {
                        dta = "";
                    }
                   
                }
                Array.Resize(ref tod2kwh, tod2kwh.Length + 1);
                tod2kwh[tod2kwh.Length - 1] = dta;
                dta = "";
                for (int r = 1; r <= 6; r++)
                {
                    dta = "";
                    try
                    {
                        SQL = "select [Cumulative Energy TZ2kWh] from Billing_Profile where [Index] = " + index[j] + "";
                    SQL = SQL + " and [History] = 'H" + r + "'";
                    OleDbCommand cmd1 = new OleDbCommand(SQL, c);
                    dta = cmd1.ExecuteScalar().ToString().Replace("kWh", "");
                    }
                    catch (Exception)
                    {
                        if (dta == null )
                        {
                            dta = "";
                        }
                       
                    }
                    Array.Resize(ref tod2kwh, tod2kwh.Length + 1);
                    tod2kwh[tod2kwh.Length - 1] = dta;
                    da = new OleDbDataAdapter(SQL, c);
                    //dt = new DataTable();
                   // da.Fill(dt);
                }
                //for (int i = 0; i < dt.Rows.Count; i++)
                //{
                //    Array.Resize(ref tod2kwh, tod2kwh.Length + 1);
                //    tod2kwh[tod2kwh.Length - 1] = dt.Rows[i][0].ToString();
                //}
                dtat = "";
                dtatt = "";
                dtattt = "";
                dta = "";
                //SQL = "SELECT [TZ1 kwh] FROM Billing_Profile WHERE Index = " + index[j] + "";
                //SQL = SQL + " and History = '" + f + "'";
                //da = new OleDbDataAdapter(SQL, c);
                //dt = new DataTable();
                //da.Fill(dt);
                //dt.NewRow();
                try
                {
                    SQL = "select [Cumulative Energy TZ3kWh] from Billing_Profile where [Index] = " + index[j] + "";
                    SQL = SQL + " and [History] = '" + f + "'";
                    OleDbCommand cmd1 = new OleDbCommand(SQL, c);
                    dta = cmd1.ExecuteScalar().ToString().Replace("kWh", "");
                }
                catch (Exception)
                {
                    if (dta == null)
                    {
                        dta = "";
                    }
                  
                }
                Array.Resize(ref tod3kwh, tod3kwh.Length + 1);
                tod3kwh[tod3kwh.Length - 1] = dta;
                dta = "";
                for (int r = 1; r <= 6; r++)
                {
                    dta = "";
                    try
                    {
                        SQL = "select [Cumulative Energy TZ3kWh] from Billing_Profile where [Index] = " + index[j] + "";
                    SQL = SQL + " and [History] = 'H" + r + "'";
                    OleDbCommand cmd1 = new OleDbCommand(SQL, c);
                    dta = cmd1.ExecuteScalar().ToString().Replace("kWh", "");
                    }
                    catch (Exception)
                    {
                        if (dta == null)
                        {
                            dta = "";
                        }
                      
                    }
                    Array.Resize(ref tod3kwh, tod3kwh.Length + 1);
                    tod3kwh[tod3kwh.Length - 1] = dta;
                    da = new OleDbDataAdapter(SQL, c);
                    //dt = new DataTable();
                  //  da.Fill(dt);
                }
                //for (int i = 0; i < dt.Rows.Count; i++)
                //{
                //    Array.Resize(ref tod3kwh, tod3kwh.Length + 1);
                //    tod3kwh[tod3kwh.Length - 1] = dt.Rows[i][0].ToString();
                //}
                dtat = "";
                dtatt = "";
                dtattt = "";
                dta = "";
                //SQL = "SELECT [TZ1 kwh] FROM Billing_Profile WHERE Index = " + index[j] + "";
                //SQL = SQL + " and History = '" + f + "'";
                //da = new OleDbDataAdapter(SQL, c);
                //dt = new DataTable();
                //da.Fill(dt);
                //dt.NewRow();
                try
                {
                    SQL = "select [Cumulative Energy TZ4kWh] from Billing_Profile where [Index] = " + index[j] + "";
                    SQL = SQL + " and [History] = '" + f + "'";
                    OleDbCommand cmd1 = new OleDbCommand(SQL, c);
                    dta = cmd1.ExecuteScalar().ToString().Replace("kWh", "");
                }
                catch (Exception)
                {
                    if (dta == null)
                    {
                        dta = "";
                    }
                   
                }
                Array.Resize(ref tod4kwh, tod4kwh.Length + 1);
                tod4kwh[tod4kwh.Length - 1] = dta;
                dta = "";
                for (int r = 1; r <= 6; r++)
                {
                    dta = "";
                    try
                    {
                        SQL = "select [Cumulative Energy TZ4kWh] from Billing_Profile where [Index] = " + index[j] + "";
                    SQL = SQL + " and [History] = 'H" + r + "'";
                    OleDbCommand cmd1 = new OleDbCommand(SQL, c);
                    dta = cmd1.ExecuteScalar().ToString().Replace("kWh", "");
                    }
                    catch (Exception)
                    {
                        if (dta == null)
                        {
                            dta = "";
                        }
                       
                    }
                    Array.Resize(ref tod4kwh, tod4kwh.Length + 1);
                    tod4kwh[tod4kwh.Length - 1] = dta;
                    da = new OleDbDataAdapter(SQL, c);
                    //dt = new DataTable();
                  //  da.Fill(dt);
                }
                //for (int i = 0; i < dt.Rows.Count; i++)
                //{
                //    Array.Resize(ref tod4kwh, tod4kwh.Length + 1);
                //    tod4kwh[tod4kwh.Length - 1] = dt.Rows[i][0].ToString();
                //}
                dtat = "";
                dtatt = "";
                dtattt = "";
                dta = "";
                //SQL = "SELECT [TZ1 kwh] FROM Billing_Profile WHERE Index = " + index[j] + "";
                //SQL = SQL + " and History = '" + f + "'";
                //da = new OleDbDataAdapter(SQL, c);
                //dt = new DataTable();
                //da.Fill(dt);
                //dt.NewRow();
                try
                {
                    SQL = "select [Cumulative Energy TZ5kWh] from Billing_Profile where [Index] = " + index[j] + "";
                    SQL = SQL + " and [History] = '" + f + "'";
                    OleDbCommand cmd1 = new OleDbCommand(SQL, c);
                    dta = cmd1.ExecuteScalar().ToString().Replace("kWh", "");
                }
                catch (Exception)
                {
                    if (dta == null)
                    {
                        dta = "";
                    }
                   
                }
                Array.Resize(ref tod5kwh, tod5kwh.Length + 1);
                tod5kwh[tod5kwh.Length - 1] = dta;
                dta = "";
                for (int r = 1; r <= 6; r++)
                {
                    dtat = "";
                    dtatt = "";
                    dtattt = "";
                    dta = "";
                    try
                    {
                        SQL = "select [Cumulative Energy TZ5kWh] from Billing_Profile where [Index] = " + index[j] + "";
                    SQL = SQL + " and [History] = 'H" + r + "'";
                    OleDbCommand cmd1 = new OleDbCommand(SQL, c);
                    dta = cmd1.ExecuteScalar().ToString().Replace("kWh", "");
                    }
                    catch (Exception)
                    {
                        if (dta == null)
                        {
                            dta = "";
                        }
                       
                    }
                    Array.Resize(ref tod5kwh, tod5kwh.Length + 1);
                    tod5kwh[tod5kwh.Length - 1] = dta;
                    da = new OleDbDataAdapter(SQL, c);
                    //dt = new DataTable();
                  //  da.Fill(dt);
                }
                //for (int i = 0; i < dt.Rows.Count; i++)
                //{
                //    Array.Resize(ref tod5kwh, tod5kwh.Length + 1);
                //    tod5kwh[tod5kwh.Length - 1] = dt.Rows[i][0].ToString();
                //}
                dtat = "";
                dtatt = "";
                dtattt = "";
                dta = "";
                //SQL = "SELECT [TZ1 kwh] FROM Billing_Profile WHERE Index = " + index[j] + "";
                //SQL = SQL + " and History = '" + f + "'";
                //da = new OleDbDataAdapter(SQL, c);
                //dt = new DataTable();
                //da.Fill(dt);
                //dt.NewRow();
                try
                {
                    SQL = "select [Cumulative Energy TZ6kWh] from Billing_Profile where [Index] = " + index[j] + "";
                    SQL = SQL + " and [History] = '" + f + "'";
                    OleDbCommand cmd1 = new OleDbCommand(SQL, c);
                    dta = cmd1.ExecuteScalar().ToString().Replace("kWh", "");
                }
                catch (Exception)
                {
                    if (dta == null)
                    {
                        dta = "";
                    }
                  
                }
                Array.Resize(ref tod6kwh, tod6kwh.Length + 1);
                tod6kwh[tod6kwh.Length - 1] = dta;
                dta = "";
                for (int r = 1; r <= 6; r++)
                {
                    dta = "";
                    try
                    {
                        SQL = "select [Cumulative Energy TZ6kWh] from Billing_Profile where [Index] = " + index[j] + "";
                    SQL = SQL + " and [History] = 'H" + r + "'";
                    OleDbCommand cmd1 = new OleDbCommand(SQL, c);
                    dta = cmd1.ExecuteScalar().ToString().Replace("kWh", "");
                    }
                    catch (Exception)
                    {
                        if (dta == null)
                        {
                            dta = "";
                        }
                       
                    }
                    Array.Resize(ref tod6kwh, tod6kwh.Length + 1);
                    tod6kwh[tod6kwh.Length - 1] = dta;
                    da = new OleDbDataAdapter(SQL, c);
                    //dt = new DataTable();
                 //   da.Fill(dt);
                }
                //for (int i = 0; i < dt.Rows.Count; i++)
                //{
                //    Array.Resize(ref tod6kwh, tod6kwh.Length + 1);
                //    tod6kwh[tod6kwh.Length - 1] = dt.Rows[i][0].ToString();
                //}
                dta = "";
                dtat = "";
                try
                {
                    SQL = "select [Maximum Demand kW-TZ2] from Billing_Profile where [Index] = " + index[j] + "";
                    SQL = SQL + " and [History] = '" + f + "'";
                    OleDbCommand cmd1 = new OleDbCommand(SQL, c);
                    dta = cmd1.ExecuteScalar().ToString().Replace("kW", "");
                    SQL = "select [MD TZ1kW -Date & Time] from Billing_Profile where [Index] = " + index[j] + "";
                    SQL = SQL + " and [History] = '" + f + "'";
                    OleDbCommand cmd = new OleDbCommand(SQL, c);
                    dtat = cmd.ExecuteScalar().ToString();
                }
                catch (Exception)
                {
                    if (dta == null && dtat == null)
                    {
                        dta = "";
                        dtat = "";
                    }
                  
                }
                Array.Resize(ref tod1md, tod1md.Length + 1);
                tod1md[tod1md.Length - 1] = dta + "," + dtat;
                dta = "";
                dtat = "";
                for (int r = 1; r <= 6; r++)
                {
                    dta = "";
                    dtat = "";
                    try
                    {
                        SQL = "select [Maximum Demand kW-TZ1] from Billing_Profile where [Index] = " + index[j] + "";
                        SQL = SQL + " and [History] = 'H" + r + "'";
                        OleDbCommand cmd1 = new OleDbCommand(SQL, c);
                        dta = cmd1.ExecuteScalar().ToString().Replace("kW", "");
                        SQL = "select [MD TZ1kW -Date & Time] from Billing_Profile where [Index] = " + index[j] + "";
                        SQL = SQL + " and [History] = 'H" + r + "'";
                        OleDbCommand cmd = new OleDbCommand(SQL, c);
                        dtat = cmd.ExecuteScalar().ToString();
                    }
                    catch (Exception)
                    {
                        if (dta == null && dtat == null)
                        {
                            dta = "";
                            dtat = "";
                        }
                       
                    }
                    Array.Resize(ref tod1md, tod1md.Length + 1);
                    tod1md[tod1md.Length - 1] = dta + "," + dtat;
                    da = new OleDbDataAdapter(SQL, c);
                    //dt = new DataTable();
                  //  da.Fill(dt);
                }
                //for (int i = 0; i < dt.Rows.Count; i++)
                //{
                //    Array.Resize(ref tod1md, tod1md.Length + 1);
                //    tod1md[tod1md.Length - 1] = dt.Rows[i][0].ToString()+","+dt.Rows[i][1].ToString();
                //}
                dta = "";
                dtat = "";
                try
                {
                    SQL = "select [Maximum Demand kW-TZ2] from Billing_Profile where [Index] = " + index[j] + "";
                    SQL = SQL + " and [History] = '" + f + "'";
                    OleDbCommand cmd1 = new OleDbCommand(SQL, c);
                    dta = cmd1.ExecuteScalar().ToString().Replace("kW", "");
                    SQL = "select [MD TZ2kW -Date & Time] from Billing_Profile where [Index] = " + index[j] + "";
                    SQL = SQL + " and [History] = '" + f + "'";
                    OleDbCommand cmd = new OleDbCommand(SQL, c);
                    dtat = cmd.ExecuteScalar().ToString();
                }
                catch (Exception)
                {
                    if (dta == null && dtat == null)
                    {
                        dta = "";
                        dtat = "";
                    }
                   
                }
                Array.Resize(ref tod2md, tod2md.Length + 1);
                tod2md[tod2md.Length - 1] = dta + "," + dtat;
                dta = "";
                dtat = "";
                for (int r = 1; r <= 6; r++)
                {
                    dta = "";
                    dtat = "";
                    try
                    {

                        SQL = "select [Maximum Demand kW-TZ2] from Billing_Profile where [Index] = " + index[j] + "";
                        SQL = SQL + " and [History] = 'H" + r + "'";
                        OleDbCommand cmd1 = new OleDbCommand(SQL, c);
                        dta = cmd1.ExecuteScalar().ToString().Replace("kW", "");
                        SQL = "select [MD TZ2kW -Date & Time] from Billing_Profile where [Index] = " + index[j] + "";
                        SQL = SQL + " and [History] = 'H" + r + "'";
                        OleDbCommand cmd = new OleDbCommand(SQL, c);
                        dtat = cmd.ExecuteScalar().ToString();
                    }
                    catch (Exception)
                    {
                        if (dta == null && dtat == null)
                        {
                            dta = "";
                            dtat = "";
                        }
                      
                    }
                    Array.Resize(ref tod2md, tod2md.Length + 1);
                    tod2md[tod2md.Length - 1] = dta + "," + dtat;
                    da = new OleDbDataAdapter(SQL, c);
                    //dt = new DataTable();
                  //  da.Fill(dt);
                }
                //for (int i = 0; i < dt.Rows.Count; i++)
                //{










                //    Array.Resize(ref tod2md, tod2md.Length + 1);
                //    tod2md[tod2md.Length - 1] = dt.Rows[i][0].ToString() +","+ dt.Rows[i][1].ToString();
                //}
                dta = "";
                dtat = "";
                try
                {
                    SQL = "select [Maximum Demand kW-TZ3] from Billing_Profile where [Index] = " + index[j] + "";
                    SQL = SQL + " and [History] = '" + f + "'";
                    OleDbCommand cmd1 = new OleDbCommand(SQL, c);
                    dta = cmd1.ExecuteScalar().ToString().Replace("kW", "");
                    SQL = "select [MD TZ3kW -Date & Time] from Billing_Profile where [Index] = " + index[j] + "";
                    SQL = SQL + " and [History] = '" + f + "'";
                    OleDbCommand cmd = new OleDbCommand(SQL, c);
                    dtat = cmd.ExecuteScalar().ToString();
                }
                catch (Exception)
                {
                    if (dta == null && dtat == null)
                    {
                        dta = "";
                        dtat = "";
                    }
                 
                }
                Array.Resize(ref tod3md, tod3md.Length + 1);
                tod3md[tod3md.Length - 1] = dta + "," + dtat;
                dta = "";
                dtat = "";
                for (int r = 1; r <= 6; r++)
                {
                    dta = "";
                    dtat = "";
                    try
                    {
                        SQL = "select [Maximum Demand kW-TZ3] from Billing_Profile where [Index] = " + index[j] + "";
                        SQL = SQL + " and [History] = 'H" + r + "'";
                        OleDbCommand cmd1 = new OleDbCommand(SQL, c);
                        dta = cmd1.ExecuteScalar().ToString().Replace("kW", "");
                        SQL = "select [MD TZ3kW -Date & Time] from Billing_Profile where [Index] = " + index[j] + "";
                        SQL = SQL + " and [History] = 'H" + r + "'";
                        OleDbCommand cmd = new OleDbCommand(SQL, c);
                        dtat = cmd.ExecuteScalar().ToString();
                    }
                    catch (Exception)
                    {
                        if (dta == null && dtat == null)
                        {
                            dta = "";
                            dtat = "";
                        }
                       
                    }
                    Array.Resize(ref tod3md, tod3md.Length + 1);
                    tod3md[tod3md.Length - 1] = dta + "," + dtat;
                }
                //for (int i = 0; i < dt.Rows.Count; i++)
                //{
                //    Array.Resize(ref tod3md, tod3md.Length + 1);
                //    tod3md[tod3md.Length - 1] = dt.Rows[i][0].ToString() +","+ dt.Rows[i][1].ToString();
                //}
                dta = "";
                dtat = "";
                try
                {
                    SQL = "select [Maximum Demand kW-TZ4] from Billing_Profile where [Index] = " + index[j] + "";
                    SQL = SQL + " and [History] = '" + f + "'";
                    OleDbCommand cmd1 = new OleDbCommand(SQL, c);
                    dta = cmd1.ExecuteScalar().ToString().Replace("kW", "");
                    SQL = "select [MD TZ4kW -Date & Time] from Billing_Profile where [Index] = " + index[j] + "";
                    SQL = SQL + " and [History] = '" + f + "'";
                    OleDbCommand cmd = new OleDbCommand(SQL, c);
                    dtat = cmd.ExecuteScalar().ToString();
                }
                catch (Exception)
                {
                    if (dta == null && dtat == null)
                    {
                        dta = "";
                        dtat = "";
                    }
                   
                }
                Array.Resize(ref tod4md, tod4md.Length + 1);
                tod4md[tod4md.Length - 1] = dta + "," + dtat;
                dta = "";
                dtat = "";
                for (int r = 1; r <= 6; r++)
                {
                    dta = "";
                    dtat = "";
                    try
                    {
                        SQL = "select [Maximum Demand kW-TZ4] from Billing_Profile where [Index] = " + index[j] + "";
                        SQL = SQL + " and [History] = 'H" + r + "'";
                        OleDbCommand cmd1 = new OleDbCommand(SQL, c);
                        dta = cmd1.ExecuteScalar().ToString().Replace("kW", "");
                        SQL = "select [MD TZ4kW -Date & Time] from Billing_Profile where [Index] = " + index[j] + "";
                        SQL = SQL + " and [History] = 'H" + r + "'";
                        OleDbCommand cmd = new OleDbCommand(SQL, c);
                        dtat = cmd.ExecuteScalar().ToString();
                    }
                    catch (Exception)
                    {
                        if (dta == null && dtat == null)
                        {
                            dta = "";
                            dtat = "";
                        }
                      
                    }
                    Array.Resize(ref tod4md, tod4md.Length + 1);
                    tod4md[tod4md.Length - 1] = dta + "," + dtat;
                }
                //for (int i = 0; i < dt.Rows.Count; i++)
                //{
                //    Array.Resize(ref tod4md, tod4md.Length + 1);
                //    tod4md[tod4md.Length - 1] = dt.Rows[i][0].ToString() +","+ dt.Rows[i][1].ToString();
                //}
                dta = "";
                dtat = "";
                try
                {
                    SQL = "select [Maximum Demand kW-TZ5] from Billing_Profile where [Index] = " + index[j] + "";
                    SQL = SQL + " and [History] = '" + f + "'";
                    OleDbCommand cmd1 = new OleDbCommand(SQL, c);
                    dta = cmd1.ExecuteScalar().ToString().Replace("kW", "");
                    SQL = "select [MD TZ5kW -Date & Time] from Billing_Profile where [Index] = " + index[j] + "";
                    SQL = SQL + " and [History] = '" + f + "'";
                    OleDbCommand cmd = new OleDbCommand(SQL, c);
                    dtat = cmd.ExecuteScalar().ToString();
                }
                catch (Exception)
                {
                    if (dta == null && dtat == null)
                    {
                        dta = "";
                        dtat = "";
                    }
                  
                }
                Array.Resize(ref tod5md, tod5md.Length + 1);
                tod5md[tod5md.Length - 1] = dta + "," + dtat;
            
                for (int r = 1; r <= 6; r++)
                {
                    dta = "";
                    dtat = "";
                    try
                    {
                        SQL = "select [Maximum Demand kW-TZ5] from Billing_Profile where [Index] = " + index[j] + "";
                        SQL = SQL + " and [History] = 'H" + r + "'";
                        OleDbCommand cmd1 = new OleDbCommand(SQL, c);
                        dta = cmd1.ExecuteScalar().ToString().Replace("kW", "");
                        SQL = "select [MD TZ5kW -Date & Time] from Billing_Profile where [Index] = " + index[j] + "";
                        SQL = SQL + " and [History] = 'H" + r + "'";
                        OleDbCommand cmd = new OleDbCommand(SQL, c);
                        dtat = cmd.ExecuteScalar().ToString();
                    }
                    catch (Exception)
                    {
                        if (dta == null && dtat == null)
                        {
                            dta = "";
                            dtat = "";
                        }
                       
                    }
                    Array.Resize(ref tod5md, tod5md.Length + 1);
                    tod5md[tod5md.Length - 1] = dta + "," + dtat;
                }
                //for (int i = 0; i < dt.Rows.Count; i++)
                //{
                //    Array.Resize(ref tod5md, tod5md.Length + 1);
                //    tod5md[tod5md.Length - 1] = dt.Rows[i][0].ToString() +","+ dt.Rows[i][1].ToString();
                //}
                dta = "";
                dtat = "";
                try
                {
                    SQL = "select [Maximum Demand kW-TZ6] from Billing_Profile where [Index] = " + index[j] + "";
                    SQL = SQL + " and [History] = '" + f + "'";
                    OleDbCommand cmd1 = new OleDbCommand(SQL, c);
                    dta = cmd1.ExecuteScalar().ToString().Replace("kW", "");
                    SQL = "select [MD TZ6kW -Date & Time] from Billing_Profile where [Index] = " + index[j] + "";
                    SQL = SQL + " and [History] = '" + f + "'";
                    OleDbCommand cmd = new OleDbCommand(SQL, c);
                    dtat = cmd.ExecuteScalar().ToString();
                }
                catch (Exception)
                {
                    if (dta == null && dtat == null)
                    {
                        dta = "";
                        dtat = "";
                    }
                   
                }
                Array.Resize(ref tod6md, tod6md.Length + 1);
                tod6md[tod6md.Length - 1] = dta + "," + dtat;
                dta = "";
                dtat = "";
                for (int r = 1; r <= 6; r++)
                {
                    dta = "";
                    dtat = "";
                    try
                    {
                        SQL = "select [Maximum Demand kW-TZ6] from Billing_Profile where [Index] = " + index[j] + "";
                        SQL = SQL + " and [History] = 'H" + r + "'";
                        OleDbCommand cmd1 = new OleDbCommand(SQL, c);
                        dta = cmd1.ExecuteScalar().ToString().Replace("kW", "");
                        SQL = "select [MD TZ6kW -Date & Time] from Billing_Profile where [Index] = " + index[j] + "";
                        SQL = SQL + " and [History] = 'H" + r + "'";
                        OleDbCommand cmd = new OleDbCommand(SQL, c);
                        dtat = cmd.ExecuteScalar().ToString();
                    }
                    catch (Exception)
                    {
                        if (dta == null && dtat == null)
                        {
                            dta = "";
                            dtat = "";
                        }
                     
                    }
                    Array.Resize(ref tod6md, tod6md.Length + 1);
                    tod6md[tod6md.Length - 1] = dta + "," + dtat;
                }
                //for (int i = 0; i < dt.Rows.Count; i++)
                //{
                //    Array.Resize(ref tod6md, tod6md.Length + 1);
                //    tod6md[tod6md.Length - 1] = dt.Rows[i][0].ToString() +","+ dt.Rows[i][1].ToString();
                //}


                SQL = "SELECT [Event Type],[Event_Status],[Real Time Clock (Date and Time)],[Cumulative Energy kWh],[Voltage Vr],[Current Ir],[Voltage],[Active ccurrent],[Index] FROM Temper_statusSort WHERE Index = " + index[j] + "";
                da = new OleDbDataAdapter(SQL, c);
                dt = new DataTable();
                da.Fill(dt);
                if (dt.Rows.Count != 0)
                {
                    for (int i = 0; i < dt.Rows.Count; i++)
                    {
                        Array.Resize(ref tampeventc, tampeventc.Length + 1);
                        tampeventc[tampeventc.Length - 1] = dt.Rows[i][0].ToString();
                        Array.Resize(ref tampstatus, tampstatus.Length + 1);
                        tampstatus[tampstatus.Length - 1] = dt.Rows[i][1].ToString();
                        Array.Resize(ref tampdate, tampdate.Length + 1);
                        tampdate[tampdate.Length - 1] = dt.Rows[i][2].ToString();
                        Array.Resize(ref tampkwh, tampkwh.Length + 1);
                        tampkwh[tampkwh.Length - 1] = dt.Rows[i][3].ToString().Replace("kWh", "");
                        Array.Resize(ref tampvoltage, tampvoltage.Length + 1);
                        tampvoltage[tampvoltage.Length - 1] = dt.Rows[i][4].ToString();
                        Array.Resize(ref tampcuurent, tampcuurent.Length + 1);
                        tampcuurent[tampcuurent.Length - 1] = dt.Rows[i][5].ToString();
                        Array.Resize(ref tampvoltageR, tampvoltageR.Length + 1);
                        tampvoltageR[tampvoltageR.Length - 1] = dt.Rows[i][6].ToString();
                        Array.Resize(ref tampcuurentR, tampcuurentR.Length + 1);
                        tampcuurentR[tampcuurentR.Length - 1] = dt.Rows[i][7].ToString();
                        Array.Resize(ref tampind, tampind.Length + 1);
                        tampind[tampind.Length - 1] = dt.Rows[i][8].ToString();

                    }
                }

           
            }
            xml_doc = new XmlDocument();

            XmlDeclaration declaration = xml_doc.CreateXmlDeclaration("1.0", "UTF-8", "yes");
            XmlComment comment = xml_doc.CreateComment("This is an XML Generated File");
            XmlElement root = xml_doc.CreateElement("CDF");
            XmlElement root1 = xml_doc.CreateElement("UTILITYTYPE");

            xml_doc.AppendChild(declaration);
            xml_doc.AppendChild(comment);
            root.AppendChild(root1);
            xml_doc.AppendChild(root);

            //  xml_doc.AppendChild(root);

            xml_doc.Save(PATH);
          //  MessageBox.Show("xml file create successfully");
        }
        #endregion
        public void exe()
        {
            if (!System.IO.Directory.Exists("C:\\DCDMontelBcs\\BCSXMLfile"))
            {

                System.IO.Directory.CreateDirectory("C:\\DCDMontelBcs\\BCSXMLfile");
            }
            createstring();
            int i = 0;


            xml_doc = new XmlDocument();
            //if (!System.IO.File.Exists(PATH))
            //{
            XmlDeclaration declaration = xml_doc.CreateXmlDeclaration("1.0", "UTF-8", "yes");
            XmlComment comment = xml_doc.CreateComment("This is an XML Generated File");
            XmlElement root = xml_doc.CreateElement("ALLIED");

            XmlNode userNode = xml_doc.CreateElement("user");
            XmlAttribute attribute = xml_doc.CreateAttribute("age");
            attribute.Value = "42";
            userNode.Attributes.Append(attribute);
            userNode.InnerText = "John Doe";
            root.AppendChild(userNode);

            userNode = xml_doc.CreateElement("user");
            attribute = xml_doc.CreateAttribute("age");
            attribute.Value = "39";
            userNode.Attributes.Append(attribute);
            userNode.InnerText = "Jane Doe";
            root.AppendChild(userNode);
            XmlElement root2 = xml_doc.CreateElement("AD");

            XmlNode userNode1 = xml_doc.CreateElement("user");
            XmlAttribute attribute1 = xml_doc.CreateAttribute("age");
            attribute1.Value = "42";
            userNode1.Attributes.Append(attribute);
            userNode1.InnerText = "John Doe";
            root2.AppendChild(userNode1);

            userNode1 = xml_doc.CreateElement("user");
            attribute1 = xml_doc.CreateAttribute("age");
            attribute1.Value = "39";
            userNode1.Attributes.Append(attribute);
            userNode1.InnerText = "Jane Doe";
            root2.AppendChild(userNode1);
            xml_doc.AppendChild(declaration);
            xml_doc.AppendChild(comment);
            xml_doc.AppendChild(root);
            xml_doc.Save(PATH);
            MessageBox.Show("xml file create successfully");
        }
        public void textreport()
        {
            createstring();
            string fname = @"C:\DCDMontelBcs\\BCSXMLfile" + DateTime.Now.ToString("dd-MM-yy HH-mm-ss") + ".xml";

            if (!System.IO.Directory.Exists("C:\\DCDMontelBcs\\BCStextfile"))
            {

                System.IO.Directory.CreateDirectory("C:\\DCDMontelBcs\\BCSXMLfile");
            }


            StreamWriter file = new StreamWriter(fname, true);
            string text = "Meter No";
            while (text.Length < 15)
                text = text + " ";
            //text = text + "Batch No";
            //while (text.Length < 25)
            //    text = text + " ";
            //text = text + "Phone No";
            //while (text.Length < 40)
            //    text = text + " ";
            text = text + "KWH[Present]";
            while (text.Length < 55)
                text = text + " ";
            text = text + "KWH[H1]";
            while (text.Length < 70)
                text = text + " ";
            text = text + "KWH[H2]";
            while (text.Length < 85)
                text = text + " ";
            text = text + "KWH[H3]";
            while (text.Length < 100)
                text = text + " ";
            text = text + "KWH[H4]";
            while (text.Length < 115)
                text = text + " ";
            text = text + "KWH[H5]";
            while (text.Length < 130)
                text = text + " ";
            text = text + "KWH[H6]";
            while (text.Length < 145)
                text = text + " ";
            text = text + "MD[Present]";
            while (text.Length < 175)
                text = text + " ";
            text = text + "MD[H1]";
            while (text.Length < 205)
                text = text + " ";
            text = text + "MD[H2]";
            while (text.Length < 235)
                text = text + " ";
            text = text + "MD[H3]";
            while (text.Length < 265)
                text = text + " ";
            text = text + "MD[H4]";
            while (text.Length < 295)
                text = text + " ";
            text = text + "MD[H5]";
            while (text.Length < 325)
                text = text + " ";
            text = text + "MD[H6]";
            while (text.Length < 355)
                text = text + " ";
            text = text + "Meter Position";
            while (text.Length < 370)
                text = text + " ";
            text = text + "Meter Remarks";
            while (text.Length < 385)
                text = text + " ";
            text = text + "Status Code";
            while (text.Length < 400)
                text = text + " ";
            //text = text + "Event Type";
            //while (text.Length < 420)
            //    text = text + " ";
            //text = text + "Neu_Occur_DateTime";
            //while (text.Length < 450)
            //    text = text + " ";
            //text = text + "Neu_Restore_DateTime";
            //while (text.Length < 480)
            //    text = text + " ";
            //text = text + "Reverse_Occur_DateTime";
            //while (text.Length < 510)
            //    text = text + " ";
            //text = text + "Reverse_Restore_DateTime";
            //while (text.Length < 540)
            //    text = text + " ";
            //text = text + "Earth_Occur_DateTime";
            //while (text.Length < 570)
            //    text = text + " ";
            //text = text + "Earth_Restore_DateTime";
            //while (text.Length < 600)
            //    text = text + " ";
            //text = text + "Reading DateTime";
            //while (text.Length < 625)
            //    text = text + " ";
            //text = text + "Reporting DateTime";
            //while (text.Length < 650)
            //    text = text + " ";
            file.WriteLine(text);

            for (int i = 0; i < mtrno.Length; i++)
            {
                text = mtrno[i];
                while (text.Length < 15)
                    text = text + " ";
                //text = text + batch[i];
                //while (text.Length < 25)
                //    text = text + " ";
                //text = text + phone_no[i];
                //while (text.Length < 40)
                //    text = text + " ";
                text = text + kwh[i * 7 + 0];
                while (text.Length < 55)
                    text = text + " ";
                text = text + kwh[i * 7 + 1];
                while (text.Length < 70)
                    text = text + " ";
                text = text + kwh[i * 7 + 2];
                while (text.Length < 85)
                    text = text + " ";
                text = text + kwh[i * 7 + 3];
                while (text.Length < 100)
                    text = text + " ";
                text = text + kwh[i * 7 + 4];
                while (text.Length < 115)
                    text = text + " ";
                text = text + kwh[i * 7 + 5];
                while (text.Length < 130)
                    text = text + " ";
                text = text + kwh[i * 7 + 6];
                while (text.Length < 145)
                    text = text + " ";
                text = text + md[i * 7 + 0];
                while (text.Length < 175)
                    text = text + " ";
                text = text + md[i * 7 + 1];
                while (text.Length < 205)
                    text = text + " ";
                text = text + md[i * 7 + 2];
                while (text.Length < 235)
                    text = text + " ";
                text = text + md[i * 7 + 3];
                while (text.Length < 265)
                    text = text + " ";
                text = text + md[i * 7 + 4];
                while (text.Length < 295)
                    text = text + " ";
                text = text + md[i * 7 + 5];
                while (text.Length < 325)
                    text = text + " ";
                text = text + md[i * 7 + 6];
                while (text.Length < 355)
                    text = text + " ";
                text = text + mtr_serial_no[i];
                while (text.Length < 370)
                    text = text + " ";
                text = text + "OK";
                while (text.Length < 385)
                    text = text + " ";
                text = text + "0B0A";
                while (text.Length < 400)
                    text = text + " ";
                //text = text + event_type[i];
                //while (text.Length < 420)
                //    text = text + " ";
                //if (neu_occur.Length > i)
                //    text = text + neu_occur[i];
                //while (text.Length < 450)
                //    text = text + " ";
                //if (neu_restore.Length > i)
                //    text = text + neu_restore[i];
                //while (text.Length < 480)
                //    text = text + " ";
                //if (rev_occur.Length > i)
                //    text = text + rev_occur[i];
                //while (text.Length < 510)
                //    text = text + " ";
                //if (rev_restore.Length > i)
                //    text = text + rev_restore[i];
                //while (text.Length < 540)
                //    text = text + " ";
                //if (earth_occur.Length > i)
                //    text = text + earth_occur[i];
                //while (text.Length < 570)
                //    text = text + " ";
                //if (earth_restore.Length > i)
                //    text = text + earth_restore[i];
                //while (text.Length < 600)
                //    text = text + " ";
                text = text + reading_dttime[i];
                while (text.Length < 625)
                    text = text + " ";
                text = text + System.DateTime.Now.ToString();
                while (text.Length < 650)
                    text = text + " ";
                file.WriteLine(text);
                text = "";
                file.WriteLine(" ");

            }
            file.Close();
            MessageBox.Show("Report generated");
        }
        private XmlDocument xml_doc;



        int ind = 0;

        string PATH;
        int kh = 0;
        string[] mrt = new string[0];
         string   []rt = new string[0];
        public void createXML(string[] mt,string[] mtrrtc)
        {
            int ln = mt.Length;
            mrt = new string[ln];
            rt = new string[ln];
            Array.Copy(mt, mrt, mt.Length);
            Array.Copy(mtrrtc, rt, mtrrtc.Length);
            //string h = DateTime.Now.ToString("dd-MM-yyyy HH-mm-ss");
            string dd = DateTime.Now.Day.ToString();
            if (dd.Length == 1)
            {
                dd = "0" + 1;
            }
            string mm = DateTime.Now.Month.ToString();
            if (mm.Length == 1)
            {
                mm = "0" + 1;
            }
            string yy = DateTime.Now.Year.ToString();
            string hh = DateTime.Now.Hour.ToString();
            if (hh.Length == 1)
            {
                hh = "0" + 1;
            }
            string mmm = DateTime.Now.Minute.ToString();
            if (mmm.Length == 1)
            {
                mmm = "0" + 1;
            }
            string sc = DateTime.Now.Second.ToString();
            if (sc.Length == 1)
            {
                sc = "0" + 1;
            }
            string dtt = yy + mm + dd + hh + mmm + sc;
            PATH = @"C:\MRD\\BCSXMLfile\\" + dtt + ".xml";
            if (!System.IO.Directory.Exists("C:\\MRD\\BCSXMLfile"))
            {

                System.IO.Directory.CreateDirectory("C:\\MRD\\BCSXMLfile");
            }
            createstring();
            int i = 0;

            OleDbConnection c = new OleDbConnection(ConnectionString);
            c.Open();
            xml_doc = new XmlDocument();
  
            XmlDeclaration declaration = xml_doc.CreateXmlDeclaration("1.0", "UTF-8", "yes");
            XmlComment comment = xml_doc.CreateComment("This is an XML Generated File");
            XmlElement root = xml_doc.CreateElement("CDF");
            XmlElement root1 = xml_doc.CreateElement("UTILITYTYPE");
            int jj = 0;
            for (int j = 0; j < mtrno.Length; j++)
            {
                jj = j;
                //Create neccessary nodes

                // XmlElement Meter2 = xml_doc.CreateElement("D3");
                XmlElement Meter = xml_doc.CreateElement("Meter");

                XmlComment coment = xml_doc.CreateComment((j + 1).ToString() + " Meter Data");
                XmlElement Meter2 = xml_doc.CreateElement("D1");
                //  Meter.AppendChild(Meter2);
                XmlElement Tempmtrno = xml_doc.CreateElement("G1");///mtrno
                XmlElement TempmtrRTC = xml_doc.CreateElement("G2");//mtrtc
                XmlElement TMRIID = xml_doc.CreateElement("G4");///mriid
                XmlElement TMRIRTC = xml_doc.CreateElement("G5");///mrirtc
                XmlElement mfdeatils = xml_doc.CreateElement("G22");
                XmlElement TPcDownloadingDate = xml_doc.CreateElement("G3");//pcdownloadingtime
                XmlElement type = xml_doc.CreateElement("G14");//5-30
                XmlElement type1 = xml_doc.CreateElement("G15");//1ph2w
                // XmlNode userNode = xml_doc.CreateElement("user");
                XmlElement Meter21 = xml_doc.CreateElement("D2");
                XmlElement TInstantaneousLoad = xml_doc.CreateElement("INSTPARAM");
                XmlElement TInstantaneousPowerFactor = xml_doc.CreateElement("INSTPARAM");
                XmlElement TInstantaneousPowerFactorR = xml_doc.CreateElement("INSTPARAM");
                XmlElement TInstantaneousPowerFactorY = xml_doc.CreateElement("INSTPARAM");
                XmlElement TInstantaneousPowerFactorB = xml_doc.CreateElement("INSTPARAM");
                XmlElement TInstantaneousCurrent = xml_doc.CreateElement("INSTPARAM");//current
                XmlElement TInstantaneousCurrentR = xml_doc.CreateElement("INSTPARAM");//current
                XmlElement TInstantaneousCurrentY = xml_doc.CreateElement("INSTPARAM");//current
                XmlElement TInstantaneousCurrentB = xml_doc.CreateElement("INSTPARAM");//current
                XmlElement TInstantaneousVoltage = xml_doc.CreateElement("INSTPARAM");///voltage
                XmlElement TInstantaneousVoltageR = xml_doc.CreateElement("INSTPARAM");///voltage
                XmlElement TInstantaneousVoltageY = xml_doc.CreateElement("INSTPARAM");///voltage
                XmlElement TInstantaneousVoltageB = xml_doc.CreateElement("INSTPARAM");///voltage
                XmlElement TInstantaneouskwh = xml_doc.CreateElement("INSTPARAM");//kwh
                XmlElement TInstantaneouskvarhlead = xml_doc.CreateElement("INSTPARAM");//kwh
                XmlElement TInstantaneouskvarhlag = xml_doc.CreateElement("INSTPARAM");//kwh
                XmlElement TInstantaneousfreq = xml_doc.CreateElement("INSTPARAM");///freq
                //XmlElement TMRIID = xml_doc.CreateElement("MRIID");
                //XmlElement TMRIRTC = xml_doc.CreateElement("MRIRTC");
                XmlElement Meter31 = xml_doc.CreateElement("D3");
                XmlElement prsntrtc = xml_doc.CreateElement("D3-00");
                XmlElement prsntrtc2 = xml_doc.CreateElement("B2");
                XmlElement h1rtc = xml_doc.CreateElement("D3-01");
                XmlElement h1rtc2 = xml_doc.CreateElement("B2");
                XmlElement h2rtc = xml_doc.CreateElement("D3-02");
                XmlElement h2rtc2 = xml_doc.CreateElement("B2");
                XmlElement h3rtc = xml_doc.CreateElement("D3-03");
                XmlElement h3rtc2 = xml_doc.CreateElement("B2");
                XmlElement h4rtc = xml_doc.CreateElement("D3-04");
                XmlElement h4rtc2 = xml_doc.CreateElement("B2");
                XmlElement h5rtc = xml_doc.CreateElement("D3-05");
                XmlElement h5rtc2 = xml_doc.CreateElement("B2");
                XmlElement h6rtc = xml_doc.CreateElement("D3-06");
                XmlElement h6rtc2 = xml_doc.CreateElement("B2");
                XmlElement Tempkwh_prsnt = xml_doc.CreateElement("B3");
                XmlElement Temptod1kwh_prsnt = xml_doc.CreateElement("B4");
                XmlElement Temptod2kwh_prsnt = xml_doc.CreateElement("B4");
                XmlElement Temptod3kwh_prsnt = xml_doc.CreateElement("B4");
                XmlElement Temptod4kwh_prsnt = xml_doc.CreateElement("B4");
                XmlElement Temptod5kwh_prsnt = xml_doc.CreateElement("B4");
                XmlElement Temptod6kwh_prsnt = xml_doc.CreateElement("B4");
                XmlElement Temptod1md_prsnt = xml_doc.CreateElement("B6");
                XmlElement Temptod2md_prsnt = xml_doc.CreateElement("B6");
                XmlElement Temptod3md_prsnt = xml_doc.CreateElement("B6");
                XmlElement Temptod4md_prsnt = xml_doc.CreateElement("B6");
                XmlElement Temptod5md_prsnt = xml_doc.CreateElement("B6");
                XmlElement Temptod6md_prsnt = xml_doc.CreateElement("B6");
                XmlElement Temptod1kwh_h1 = xml_doc.CreateElement("B4");
                XmlElement Temptod2kwh_h1 = xml_doc.CreateElement("B4");
                XmlElement Temptod3kwh_h1 = xml_doc.CreateElement("B4");
                XmlElement Temptod4kwh_h1 = xml_doc.CreateElement("B4");
                XmlElement Temptod5kwh_h1 = xml_doc.CreateElement("B4");
                XmlElement Temptod6kwh_h1 = xml_doc.CreateElement("B4");
                XmlElement Temptod1md_h1 = xml_doc.CreateElement("B6");
                XmlElement Temptod2md_h1 = xml_doc.CreateElement("B6");
                XmlElement Temptod3md_h1 = xml_doc.CreateElement("B6");
                XmlElement Temptod4md_h1 = xml_doc.CreateElement("B6");
                XmlElement Temptod5md_h1 = xml_doc.CreateElement("B6");
                XmlElement Temptod6md_h1 = xml_doc.CreateElement("B6");
                XmlElement Temptod1kwh_h2 = xml_doc.CreateElement("B4");
                XmlElement Temptod2kwh_h2 = xml_doc.CreateElement("B4");
                XmlElement Temptod3kwh_h2 = xml_doc.CreateElement("B4");
                XmlElement Temptod4kwh_h2 = xml_doc.CreateElement("B4");
                XmlElement Temptod5kwh_h2 = xml_doc.CreateElement("B4");
                XmlElement Temptod6kwh_h2 = xml_doc.CreateElement("B4");
                XmlElement Temptod1md_h2 = xml_doc.CreateElement("B6");
                XmlElement Temptod2md_h2 = xml_doc.CreateElement("B6");
                XmlElement Temptod3md_h2 = xml_doc.CreateElement("B6");
                XmlElement Temptod4md_h2 = xml_doc.CreateElement("B6");
                XmlElement Temptod5md_h2 = xml_doc.CreateElement("B6");
                XmlElement Temptod6md_h2 = xml_doc.CreateElement("B6");
                XmlElement Temptod1kwh_h3 = xml_doc.CreateElement("B4");
                XmlElement Temptod2kwh_h3 = xml_doc.CreateElement("B4");
                XmlElement Temptod3kwh_h3 = xml_doc.CreateElement("B4");
                XmlElement Temptod4kwh_h3 = xml_doc.CreateElement("B4");
                XmlElement Temptod5kwh_h3 = xml_doc.CreateElement("B4");
                XmlElement Temptod6kwh_h3 = xml_doc.CreateElement("B4");
                XmlElement Temptod1md_h3 = xml_doc.CreateElement("B6");
                XmlElement Temptod2md_h3 = xml_doc.CreateElement("B6");
                XmlElement Temptod3md_h3 = xml_doc.CreateElement("B6");
                XmlElement Temptod4md_h3 = xml_doc.CreateElement("B6");
                XmlElement Temptod5md_h3 = xml_doc.CreateElement("B6");
                XmlElement Temptod6md_h3 = xml_doc.CreateElement("B6");
                XmlElement Temptod1kwh_h4 = xml_doc.CreateElement("B4");
                XmlElement Temptod2kwh_h4 = xml_doc.CreateElement("B4");
                XmlElement Temptod3kwh_h4 = xml_doc.CreateElement("B4");
                XmlElement Temptod4kwh_h4 = xml_doc.CreateElement("B4");
                XmlElement Temptod5kwh_h4 = xml_doc.CreateElement("B4");
                XmlElement Temptod6kwh_h4 = xml_doc.CreateElement("B4");
                XmlElement Temptod1md_h4 = xml_doc.CreateElement("B6");
                XmlElement Temptod2md_h4 = xml_doc.CreateElement("B6");
                XmlElement Temptod3md_h4 = xml_doc.CreateElement("B6");
                XmlElement Temptod4md_h4 = xml_doc.CreateElement("B6");
                XmlElement Temptod5md_h4 = xml_doc.CreateElement("B6");
                XmlElement Temptod6md_h4 = xml_doc.CreateElement("B6");
                XmlElement Temptod1kwh_h5 = xml_doc.CreateElement("B4");
                XmlElement Temptod2kwh_h5 = xml_doc.CreateElement("B4");
                XmlElement Temptod3kwh_h5 = xml_doc.CreateElement("B4");
                XmlElement Temptod4kwh_h5 = xml_doc.CreateElement("B4");
                XmlElement Temptod5kwh_h5 = xml_doc.CreateElement("B4");
                XmlElement Temptod6kwh_h5 = xml_doc.CreateElement("B4");
                XmlElement Temptod1md_h5 = xml_doc.CreateElement("B6");
                XmlElement Temptod2md_h5 = xml_doc.CreateElement("B6");
                XmlElement Temptod3md_h5 = xml_doc.CreateElement("B6");
                XmlElement Temptod4md_h5 = xml_doc.CreateElement("B6");
                XmlElement Temptod5md_h5 = xml_doc.CreateElement("B6");
                XmlElement Temptod6md_h5 = xml_doc.CreateElement("B6");
                XmlElement Temptod1kwh_h6 = xml_doc.CreateElement("B4");
                XmlElement Temptod2kwh_h6 = xml_doc.CreateElement("B4");
                XmlElement Temptod3kwh_h6 = xml_doc.CreateElement("B4");
                XmlElement Temptod4kwh_h6 = xml_doc.CreateElement("B4");
                XmlElement Temptod5kwh_h6 = xml_doc.CreateElement("B4");
                XmlElement Temptod6kwh_h6 = xml_doc.CreateElement("B4");
                XmlElement Temptod1md_h6 = xml_doc.CreateElement("B6");
                XmlElement Temptod2md_h6 = xml_doc.CreateElement("B6");
                XmlElement Temptod3md_h6 = xml_doc.CreateElement("B6");
                XmlElement Temptod4md_h6 = xml_doc.CreateElement("B6");
                XmlElement Temptod5md_h6 = xml_doc.CreateElement("B6");
                XmlElement Temptod6md_h6 = xml_doc.CreateElement("B6");
                XmlElement TempkWh_H1 = xml_doc.CreateElement("B3");
                XmlElement TempkWh_H2 = xml_doc.CreateElement("B3");
                XmlElement TempkWh_H3 = xml_doc.CreateElement("B3");
                XmlElement TempkWh_H4 = xml_doc.CreateElement("B3");
                XmlElement TempkWh_H5 = xml_doc.CreateElement("B3");
                XmlElement TempkWh_H6 = xml_doc.CreateElement("B3");
                XmlElement Tempmd_prsnt = xml_doc.CreateElement("B5");
                //XmlElement Tempmd_prsnt = xml_doc.CreateElement("MD_Present");
                XmlElement Tempmd_H1 = xml_doc.CreateElement("B5");
                XmlElement Tempmd_H2 = xml_doc.CreateElement("B5");
                XmlElement Tempmd_H3 = xml_doc.CreateElement("B5");
                XmlElement Tempmd_H4 = xml_doc.CreateElement("B5");
                XmlElement Tempmd_H5 = xml_doc.CreateElement("B5");
                XmlElement Tempmd_H6 = xml_doc.CreateElement("B5");
                XmlElement tampevent = xml_doc.CreateElement("D5");
                ///earthocur//
                XmlElement tamprtcearthoc = xml_doc.CreateElement("EVENT");
                XmlElement Tampsanpvolearthoc = xml_doc.CreateElement("SNAPSHOT");
                XmlElement Tampsanpcurrearthoc = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpvolearthocR = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpcurrearthocR = xml_doc.CreateElement("SNAPSHOT");
                XmlElement Tampsanpkwhearthoc = xml_doc.CreateElement("SNAPSHOT");
                ///
                ///earthres///
                XmlElement tamprtcearthre = xml_doc.CreateElement("EVENT");
                XmlElement Tampsanpvolearthre = xml_doc.CreateElement("SNAPSHOT");
                XmlElement Tampsanpcurrearthre = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpvolearthreR = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpcurrearthreR = xml_doc.CreateElement("SNAPSHOT");
                XmlElement Tampsanpkwhearthre = xml_doc.CreateElement("SNAPSHOT");
                ////Neutral occur
                XmlElement tamprtcneuoc = xml_doc.CreateElement("EVENT");
                XmlElement Tampsanpvolneuoc = xml_doc.CreateElement("SNAPSHOT");
                XmlElement Tampsanpcurrneuoc = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpvolneuocR = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpcurrneuocR = xml_doc.CreateElement("SNAPSHOT");
                XmlElement Tampsanpkwhneuoc = xml_doc.CreateElement("SNAPSHOT");
                ///neutral restro

                XmlElement tamprtcneure = xml_doc.CreateElement("EVENT");
                XmlElement Tampsanpvolneure = xml_doc.CreateElement("SNAPSHOT");
                XmlElement Tampsanpcurrneure = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpvolneureR = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpcurrneureR = xml_doc.CreateElement("SNAPSHOT");
                XmlElement Tampsanpkwhneure = xml_doc.CreateElement("SNAPSHOT");





                ////Neutraldis occur
                XmlElement tamprtcneudisoc = xml_doc.CreateElement("EVENT");
                XmlElement Tampsanpvolneudisoc = xml_doc.CreateElement("SNAPSHOT");
                XmlElement Tampsanpcurrneudisoc = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpvolneudisocR = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpcurrneudisocR = xml_doc.CreateElement("SNAPSHOT");
                XmlElement Tampsanpkwhneudisoc = xml_doc.CreateElement("SNAPSHOT");

                ///neutraldis restro

                XmlElement tamprtcneudisre = xml_doc.CreateElement("EVENT");
                XmlElement Tampsanpvolneudisre = xml_doc.CreateElement("SNAPSHOT");
                XmlElement Tampsanpcurrneudisre = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpvolneudisreR = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpcurrneudisreR = xml_doc.CreateElement("SNAPSHOT");
                XmlElement Tampsanpkwhneudisre = xml_doc.CreateElement("SNAPSHOT");



                ////magoccur
                XmlElement tamprtcmagoc = xml_doc.CreateElement("EVENT");
                XmlElement Tampsanpvolmagoc = xml_doc.CreateElement("SNAPSHOT");
                XmlElement Tampsanpcurrmagoc = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpvolmagocR = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpcurrmagocR = xml_doc.CreateElement("SNAPSHOT");
                XmlElement Tampsanpkwhmagoc = xml_doc.CreateElement("SNAPSHOT");
                ///magrest
                XmlElement tamprtcmagre = xml_doc.CreateElement("EVENT");
                XmlElement Tampsanpvolmagre = xml_doc.CreateElement("SNAPSHOT");
                XmlElement Tampsanpcurrmagre = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpvolmagreR = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpcurrmagreR = xml_doc.CreateElement("SNAPSHOT");
                XmlElement Tampsanpkwhmagre = xml_doc.CreateElement("SNAPSHOT");
                //reversco
                XmlElement tamprtcrevoc = xml_doc.CreateElement("EVENT");
                XmlElement Tampsanpvolrevoc = xml_doc.CreateElement("SNAPSHOT");
                XmlElement Tampsanpcurrrevoc = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpvolrevocR = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpcurrrevocR = xml_doc.CreateElement("SNAPSHOT");
                XmlElement Tampsanpkwhrevoc = xml_doc.CreateElement("SNAPSHOT");
                ///resverres
                XmlElement tamprtcrevre = xml_doc.CreateElement("EVENT");
                XmlElement Tampsanpvolrevre = xml_doc.CreateElement("SNAPSHOT");
                XmlElement Tampsanpcurrrevre = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpvolrevreR = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpcurrrevreR = xml_doc.CreateElement("SNAPSHOT");
                XmlElement Tampsanpkwhrevre = xml_doc.CreateElement("SNAPSHOT");
                ///
                //Rreversco
                XmlElement tamprtcRCTREVoc = xml_doc.CreateElement("EVENT");
                XmlElement TampsanpvolRCTREVoc = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpcurrRCTREVoc = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpvolRCTREVocR = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpcurrRCTREVocR = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpkwhRCTREVoc = xml_doc.CreateElement("SNAPSHOT");
                ///Rresverres
                XmlElement tamprtcRCTREVre = xml_doc.CreateElement("EVENT");
                XmlElement TampsanpvolRCTREVre = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpcurrRCTREVre = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpvolRCTREVreR = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpcurrRCTREVreR = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpkwhRCTREVre = xml_doc.CreateElement("SNAPSHOT");

                //Breversco
                XmlElement tamprtcBCTREVoc = xml_doc.CreateElement("EVENT");
                XmlElement TampsanpvolBCTREVoc = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpcurrBCTREVoc = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpvolBCTREVocR = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpcurrBCTREVocR = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpkwhBCTREVoc = xml_doc.CreateElement("SNAPSHOT");
                ///Bresverres
                XmlElement tamprtcBCTREVre = xml_doc.CreateElement("EVENT");
                XmlElement TampsanpvolBCTREVre = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpcurrBCTREVre = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpvolBCTREVreR = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpcurrBCTREVreR = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpkwhBCTREVre = xml_doc.CreateElement("SNAPSHOT");

                //Yreversco
                XmlElement tamprtcYCTREVoc = xml_doc.CreateElement("EVENT");
                XmlElement TampsanpvolYCTREVoc = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpcurrYCTREVoc = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpvolYCTREVocR = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpcurrYCTREVocR = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpkwhYCTREVoc = xml_doc.CreateElement("SNAPSHOT");
                ///Yresverres
                XmlElement tamprtcYCTREVre = xml_doc.CreateElement("EVENT");
                XmlElement TampsanpvolYCTREVre = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpcurrYCTREVre = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpvolYCTREVreR = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpcurrYCTREVreR = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpkwhYCTREVre = xml_doc.CreateElement("SNAPSHOT");


                ///Rctopenre
                XmlElement tamprtcRCTOPre = xml_doc.CreateElement("EVENT");
                XmlElement TampsanpvolRCTOPre = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpcurrRCTOPre = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpvolRCTOPreR = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpcurrRCTOPreR = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpkwhRCTOPre = xml_doc.CreateElement("SNAPSHOT");

                //Rctopenoc
                XmlElement tamprtcRCTOPoc = xml_doc.CreateElement("EVENT");
                XmlElement TampsanpvolRCTOPoc = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpcurrRCTOPoc = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpvolRCTOPocR = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpcurrRCTOPocR = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpkwhRCTOPoc = xml_doc.CreateElement("SNAPSHOT");

                //BCTOPENoc
                XmlElement tamprtcBCTOPoc = xml_doc.CreateElement("EVENT");
                XmlElement TampsanpvolBCTOPoc = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpcurrBCTOPoc = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpvolBCTOPocR = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpcurrBCTOPocR = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpkwhBCTOPoc = xml_doc.CreateElement("SNAPSHOT");
                ///Bctopenre
                XmlElement tamprtcBCTOPre = xml_doc.CreateElement("EVENT");
                XmlElement TampsanpvolBCTOPre = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpcurrBCTOPre = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpvolBCTOPreR = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpcurrBCTOPreR = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpkwhBCTOPre = xml_doc.CreateElement("SNAPSHOT");

                //YCTOPENoc
                XmlElement tamprtcYCTOPoc = xml_doc.CreateElement("EVENT");
                XmlElement TampsanpvolYCTOPoc = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpcurrYCTOPoc = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpvolYCTOPocR = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpcurrYCTOPocR = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpkwhYCTOPoc = xml_doc.CreateElement("SNAPSHOT");
                ///YCTOPENre
                XmlElement tamprtcYCTOPre = xml_doc.CreateElement("EVENT");
                XmlElement TampsanpvolYCTOPre = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpcurrYCTOPre = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpvolYCTOPreR = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpcurrYCTOPreR = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpkwhYCTOPre = xml_doc.CreateElement("SNAPSHOT");


                ///RVTLINKRE
                XmlElement tamprtcRVTLINKre = xml_doc.CreateElement("EVENT");
                XmlElement TampsanpvolRVTLINKre = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpcurrRVTLINKre = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpvolRVTLINKreR = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpcurrRVTLINKreR = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpkwhRVTLINKre = xml_doc.CreateElement("SNAPSHOT");

                //RVTLINKoc
                XmlElement tamprtcRVTLINKoc = xml_doc.CreateElement("EVENT");
                XmlElement TampsanpvolRVTLINKoc = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpcurrRVTLINKoc = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpvolRVTLINKocR = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpcurrRVTLINKocR = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpkwhRVTLINKoc = xml_doc.CreateElement("SNAPSHOT");

                //BVTLINKoc
                XmlElement tamprtcBVTLINKoc = xml_doc.CreateElement("EVENT");
                XmlElement TampsanpvolBVTLINKoc = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpcurrBVTLINKoc = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpvolBVTLINKocR = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpcurrBVTLINKocR = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpkwhBVTLINKoc = xml_doc.CreateElement("SNAPSHOT");
                ///BVTLINKre
                XmlElement tamprtcBVTLINKre = xml_doc.CreateElement("EVENT");
                XmlElement TampsanpvolBVTLINKre = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpcurrBVTLINKre = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpvolBVTLINKreR = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpcurrBVTLINKreR = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpkwhBVTLINKre = xml_doc.CreateElement("SNAPSHOT");

                //YVTLINKoc
                XmlElement tamprtcYVTLINKoc = xml_doc.CreateElement("EVENT");
                XmlElement TampsanpvolYVTLINKoc = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpcurrYVTLINKoc = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpvolYVTLINKocR = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpcurrYVTLINKocR = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpkwhYVTLINKoc = xml_doc.CreateElement("SNAPSHOT");
                ///YVTLINKre
                XmlElement tamprtcYVTLINKre = xml_doc.CreateElement("EVENT");
                XmlElement TampsanpvolYVTLINKre = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpcurrYVTLINKre = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpvolYVTLINKreR = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpcurrYVTLINKreR = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpkwhYVTLINKre = xml_doc.CreateElement("SNAPSHOT");

                ///Very LPF OCCUR

                XmlElement tamprtcLPFoc = xml_doc.CreateElement("EVENT");
                XmlElement TampsanpvolLPFoc = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpcurrLPFoc = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpvolLPFocR = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpcurrLPFocR = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpkwhLPFoc = xml_doc.CreateElement("SNAPSHOT");
                ///Very LPF RESTORE
                XmlElement tamprtcLPFre = xml_doc.CreateElement("EVENT");
                XmlElement TampsanpvolLPFre = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpcurrLPFre = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpvolLPFreR = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpcurrLPFreR = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpkwhLPFre = xml_doc.CreateElement("SNAPSHOT");



                ///CT bYpASS OCCUR

                XmlElement tamprtcCTBYPASSoc = xml_doc.CreateElement("EVENT");
                XmlElement TampsanpvolCTBYPASSoc = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpcurrCTBYPASSoc = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpvolCTBYPASSocR = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpcurrCTBYPASSocR = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpkwhCTBYPASSoc = xml_doc.CreateElement("SNAPSHOT");
                ///CT bYpASS RESTORE
                XmlElement tamprtcCTBYPASSre = xml_doc.CreateElement("EVENT");
                XmlElement TampsanpvolCTBYPASSre = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpcurrCTBYPASSre = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpvolCTBYPASSreR = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpcurrCTBYPASSreR = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpkwhCTBYPASSre = xml_doc.CreateElement("SNAPSHOT");


                ///Over Current OCCUR

                XmlElement tamprtcOVERCURRoc = xml_doc.CreateElement("EVENT");
                XmlElement TampsanpvolOVERCURRoc = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpcurrOVERCURRoc = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpvolOVERCURRocR = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpcurrOVERCURRocR = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpkwhOVERCURRoc = xml_doc.CreateElement("SNAPSHOT");
                ///Over Current  RESTORE
                XmlElement tamprtcOVERCURRre = xml_doc.CreateElement("EVENT");
                XmlElement TampsanpvolOVERCURRre = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpcurrOVERCURRre = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpvolOVERCURRreR = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpcurrOVERCURRreR = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpkwhOVERCURRre = xml_doc.CreateElement("SNAPSHOT");

                ///Over VOLTAGE OCCUR

                XmlElement tamprtcOVERVOLToc = xml_doc.CreateElement("EVENT");
                XmlElement TampsanpvolOVERVOLToc = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpcurrOVERVOLToc = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpvolOVERVOLTocR = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpcurrOVERVOLTocR = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpkwhOVERVOLToc = xml_doc.CreateElement("SNAPSHOT");
                ///Over VOLTAGE  RESTORE
                XmlElement tamprtcOVERVOLTre = xml_doc.CreateElement("EVENT");
                XmlElement TampsanpvolOVERVOLTre = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpcurrOVERVOLTre = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpvolOVERVOLTreR = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpcurrOVERVOLTreR = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpkwhOVERVOLTre = xml_doc.CreateElement("SNAPSHOT");

                ///low voltage OCCUR

                XmlElement tamprtcLowVOLToc = xml_doc.CreateElement("EVENT");
                XmlElement TampsanpvolLowVOLToc = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpcurrLowVOLToc = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpvolLowVOLTocR = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpcurrLowVOLTocR = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpkwhLowVOLToc = xml_doc.CreateElement("SNAPSHOT");
                ///low VOLTAGE  RESTORE
                XmlElement tamprtcLowVOLTre = xml_doc.CreateElement("EVENT");
                XmlElement TampsanpvolLowVOLTre = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpcurrLowVOLTre = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpvolLowVOLTreR = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpcurrLowVOLTreR = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpkwhLowVOLTre = xml_doc.CreateElement("SNAPSHOT");

                ///voltage Unbalance OCCUR
                XmlElement tamprtcVOLUNBALoc = xml_doc.CreateElement("EVENT");
                XmlElement TampsanpvolVOLUNBALoc = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpcurrVOLUNBALoc = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpvolVOLUNBALocR = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpcurrVOLUNBALocR = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpkwhVOLUNBALoc = xml_doc.CreateElement("SNAPSHOT");
                ///VOLTAGE Unbalance  RESTORE
                XmlElement tamprtcVOLUNBALre = xml_doc.CreateElement("EVENT");
                XmlElement TampsanpvolVOLUNBALre = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpcurrVOLUNBALre = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpvolVOLUNBALreR = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpcurrVOLUNBALreR = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpkwhVOLUNBALre = xml_doc.CreateElement("SNAPSHOT");

                ///Current Unbalance OCCUR
                XmlElement tamprtcCURRUNBALoc = xml_doc.CreateElement("EVENT");
                XmlElement TampsanpvolCURRUNBALoc = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpcurrCURRUNBALoc = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpvolCURRUNBALocR = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpcurrCURRUNBALocR = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpkwhCURRUNBALoc = xml_doc.CreateElement("SNAPSHOT");
                ///Current Unbalance  RESTORE
                XmlElement tamprtcCURRUNBALre = xml_doc.CreateElement("EVENT");
                XmlElement TampsanpvolCURRUNBALre = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpcurrCURRUNBALre = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpvolCURRUNBALreR = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpcurrCURRUNBALreR = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpkwhCURRUNBALre = xml_doc.CreateElement("SNAPSHOT");


                XmlElement Tempevent_type = xml_doc.CreateElement("Event_type");
                XmlElement Tempneu_occur = xml_doc.CreateElement("Neu_occur");
                XmlElement Tempneu_restore = xml_doc.CreateElement("Neu_restore");
                XmlElement Temprev_occur = xml_doc.CreateElement("Rev_occur_dttme");
                XmlElement Temprev_restore = xml_doc.CreateElement("Rev_restore_dttme");
                XmlElement Tempearth_occur = xml_doc.CreateElement("Earth_occur_dttme");
                XmlElement Tempearth_restore = xml_doc.CreateElement("Earth_restore_dttme");
                XmlElement Tempreading_dttime = xml_doc.CreateElement("Reading_dttime");
                XmlElement Tempreporting_dttime = xml_doc.CreateElement("Reporting_dttime");
                // XmlElement root1 = xml_doc.CreateElement("D3");



                //Add the values for each nodes
                if (mtrno.Length != 0)
                {
                    Tempmtrno.InnerText = mtrno[j];
                }
                else
                {
                    Tempmtrno.InnerText = " ";
                }
                if (RTC.Length != 0)
                {
                    TempmtrRTC.InnerText = RTC[j];
                }
                else
                {
                    TempmtrRTC.InnerText = " ";
                }

                type.InnerText = "05-30";
                if (mtrtype[j].Contains("3P-4W"))
                {
                    type1.InnerText = "3ph-4W";
                }
                else
                {
                    type1.InnerText = "1ph-2W";
                }
                //   TInstantaneousLoad.InnerText = InstantaneousLoad[j];
                //   TInstantaneousPowerFactor.InnerText = InstantaneousPowerFactor[j];
                //    TInstantaneousCurrent.InnerText = InstantaneousCurrent[j];
                //    TInstantaneousVoltage.InnerText = InstantaneousVoltage[j];
                TPcDownloadingDate.InnerText = PcDownloadingDate[j];
                TMRIID.InnerText = MRIID[j];
                TMRIRTC.InnerText = MRIRTC[j];
                //Tempkwh.InnerText = "";                    
                //    string tempkwh = kwh[i];
                //    string tempkwhh1 = kwh[i + 1];
                //    string tempkwhh2 = kwh[i + 2];
                //    string tempkwhh3 = kwh[i + 3];
                //    string tempkwhh4 = kwh[i + 4];
                //    string tempkwhh5 = kwh[i + 5];
                //    string tempkwhh6 = kwh[i + 6];
                //     // TempkWh_H1.InnerText = kwh[i + 1];
                //     // TempkWh_H2.InnerText = kwh[i + 2];
                //     // TempkWh_H3.InnerText = kwh[i + 3];
                //    //  TempkWh_H4.InnerText = kwh[i + 4];
                //    //  TempkWh_H5.InnerText = kwh[i + 5];
                //    //  TempkWh_H6.InnerText = kwh[i + 6];
                //      string temptod1kwh = tod1kwh[i];
                //      string temptod2kwh = tod2kwh[i];
                //      string temptod1kwhh1 = tod1kwh[i + 1];
                //      string temptod2kwhh1 = tod2kwh[i + 1];
                //      string temptod1kwhh2 = tod1kwh[i + 2];
                //      string temptod2kwhh2 = tod2kwh[i + 2];
                //      string temptod1kwhh3 = tod1kwh[i + 3];
                //      string temptod2kwhh3 = tod2kwh[i + 3];
                //      string temptod1kwhh4 = tod1kwh[i + 4];
                //      string temptod2kwhh4 = tod2kwh[i + 4];
                //      string temptod1kwhh5 = tod1kwh[i + 5];
                //      string temptod2kwhh5 = tod2kwh[i + 5];
                //      string temptod1kwhh6 = tod1kwh[i + 6];
                //      string temptod2kwhh6 = tod2kwh[i + 6];
                //      //Tempmd.InnerText = "";
                //string tempmd_prsnt = md[i];
                //   int h = md[0].Length-17;

                string[] hh12 = new string[0];

                string prntdate = "";
                hh12 = md[0].Split(',');
                if (hh12[1] != "00/00/00 00:00:00")
                {
                    prntdate = hh12[1];
                }
                else
                {
                    prntdate = "00/00/00 00:00:00";
                }

                // string prntdate = md[0].Substring(h, 8) + "" + "00:00";
                //   string h1kwhmdtime = md[i+1].Substring(h, 14);
                //   string dateh1 = md[i + 1].Substring(h, 8)+""+"00:00";
                //   string h1md = md[i+1].Substring(0, h);
                ////   Tempmd_H1.InnerText = md[i + 1];
                //   string h2kwhmdtime = md[i + 2].Substring(h, 14);
                //   string h2md = md[i + 2].Substring(0, h);
                //   string dateh2 = md[i + 2].Substring(h, 8) + "" + "00:00";
                //   string h3kwhmdtime = md[i + 3].Substring(h, 14);
                //   string h3md = md[i + 3].Substring(0, h);
                //   string dateh3 = md[i + 3].Substring(h, 8) + "" + "00:00";
                //   string h4kwhmdtime = md[i + 4].Substring(h, 14);
                //   string h4md = md[i + 4].Substring(0, h);
                //   string dateh4 = md[i + 4].Substring(h, 8) + "" + "00:00";
                //   string h5kwhmdtime = md[i + 5].Substring(h, 14);
                //   string h5md = md[i + 5].Substring(0, h);
                //   string dateh5 = md[i + 5].Substring(h, 8) + "" + "00:00";
                //   string h6kwhmdtime = md[i + 6].Substring(h, 14);
                //   string h6md = md[i + 6].Substring(0, h);
                //   string dateh6 = md[i + 6].Substring(h, 8) + "" + "00:00";
                //  // Tempmd_H2.InnerText = md[i + 2];
                //   //Tempmd_H3.InnerText = md[i + 3];
                //   //Tempmd_H4.InnerText = md[i + 4];
                //   //Tempmd_H5.InnerText = md[i + 5];
                //   //Tempmd_H6.InnerText = md[i + 6];
                //   string temptod1mdtime = tod1md[i].Substring(h,14);
                //   string temptod1md = tod1md[i].Substring(0, h);
                //   string temptod2mdtime = tod2md[i].Substring(h, 14);
                //   string temptod2md = tod2md[i].Substring(0, h);
                //   string temptod1mdtimeh1 = tod1md[i+1].Substring(h, 14);
                //   string temptod1mdh1 = tod1md[i+1].Substring(0, h);
                //   string temptod2mdtimeh1 = tod2md[i+1].Substring(h, 14);
                //   string temptod2mdh1 = tod2md[i+1].Substring(0, h);
                //   string temptod1mdtimeh2 = tod1md[i + 2].Substring(h, 14);
                //   string temptod1mdh2 = tod1md[i + 2].Substring(0, h);
                //   string temptod2mdtimeh2 = tod2md[i + 2].Substring(h, 14);
                //   string temptod2mdh2 = tod2md[i + 2].Substring(0, h);
                //   string temptod1mdtimeh3 = tod1md[i + 3].Substring(h, 14);
                //   string temptod1mdh3 = tod1md[i + 3].Substring(0, h);
                //   string temptod2mdtimeh3 = tod2md[i + 3].Substring(h, 14);
                //   string temptod2mdh3 = tod2md[i + 3].Substring(0, h);
                //   string temptod1mdtimeh4 = tod1md[i + 4].Substring(h, 14);
                //   string temptod1mdh4 = tod1md[i + 4].Substring(0, h);
                //   string temptod2mdtimeh4 = tod2md[i + 4].Substring(h, 14);
                //   string temptod2mdh4 = tod2md[i + 4].Substring(0, h);
                //   string temptod1mdtimeh5 = tod1md[i + 5].Substring(h, 14);
                //   string temptod1mdh5 = tod1md[i + 5].Substring(0, h);
                //   string temptod2mdtimeh5 = tod2md[i +5].Substring(h, 14);
                //   string temptod2mdh5 = tod2md[i + 5].Substring(0, h);
                //   string temptod1mdtimeh6 = tod1md[i + 6].Substring(h, 14);
                //   string temptod1mdh6 = tod1md[i + 6].Substring(0, h);
                //   string temptod2mdtimeh6 = tod2md[i + 6].Substring(h, 14);
                //   string temptod2mdh6 = tod2md[i + 6].Substring(0, h);

                i = i + 7;
                
                if (event_type.Length != 0)
                {
                    Tempevent_type.InnerText = event_type[j];
                }
                else
                {
                    Tempevent_type.InnerText = " ";
                }
                if (neu_occur.Length != 0)
                {
                    Tempneu_occur.InnerText = neu_occur[j];
                }
                else
                {
                    Tempneu_occur.InnerText = " ";
                }
                if (neu_restore.Length != 0)
                {
                    Tempneu_restore.InnerText = neu_restore[j];
                }
                else
                {
                    Tempneu_restore.InnerText = " ";
                }
                if (rev_occur.Length != 0)
                {
                    Temprev_occur.InnerText = rev_occur[j];
                }
                else
                {
                    Temprev_occur.InnerText = " ";
                }
                if (rev_restore.Length != 0)
                {
                    Temprev_restore.InnerText = rev_restore[j];
                }
                else
                {
                    Temprev_restore.InnerText = " ";
                }
                if (earth_occur.Length != 0)
                {
                    Tempearth_occur.InnerText = earth_occur[j];
                }
                else
                {
                    Tempearth_occur.InnerText = " ";
                }
                if (earth_restore.Length != 0)
                {
                    Tempearth_restore.InnerText = earth_restore[j];
                }
                else
                {
                    Tempearth_restore.InnerText = " ";
                }
                if (reading_dttime.Length != 0)
                {
                    Tempreading_dttime.InnerText = reading_dttime[j];
                }
                else
                {
                    Tempreading_dttime.InnerText = " ";
                }
                Tempreporting_dttime.InnerText = System.DateTime.Now.ToString();

                //Construct the document
                //  root.AppendChild(Meter2);

                root.AppendChild(Meter);
                root1.AppendChild(Meter);
                XmlAttribute attributerr = xml_doc.CreateAttribute("CODE");
                attributerr.Value = "1";
                root1.Attributes.Append(attributerr);
                Meter.AppendChild(coment);
                Meter.AppendChild(Meter2);
                Meter2.AppendChild(Tempmtrno);
                Meter2.AppendChild(TempmtrRTC);

                Meter2.AppendChild(TPcDownloadingDate);
                Meter2.AppendChild(TMRIID);
                Meter2.AppendChild(TMRIRTC);
                Meter2.AppendChild(type);
                Meter2.AppendChild(type1);
                XmlAttribute attribute1 = xml_doc.CreateAttribute("NAME");
                attribute1.Value = mtrname[j]; ;
                mfdeatils.Attributes.Append(attribute1);
                XmlAttribute attribute = xml_doc.CreateAttribute("CODE");
                attribute.Value = "";
                mfdeatils.Attributes.Append(attribute);


                Meter2.AppendChild(mfdeatils);
                Meter.AppendChild(Meter2);


           

                

                XmlAttribute attributecu1r = xml_doc.CreateAttribute("CODE");
                attributecu1r.Value = "P2-1-1-1-0";
                TInstantaneousCurrentR.Attributes.Append(attributecu1r);
                XmlAttribute attributecu2r = xml_doc.CreateAttribute("UNIT");
                attributecu2r.Value = "A";
                TInstantaneousCurrentR.Attributes.Append(attributecu2r);
                XmlAttribute attributecur = xml_doc.CreateAttribute("VALUE");
                attributecur.Value = InstantaneousCurrentR[j];
                TInstantaneousCurrentR.Attributes.Append(attributecur);

                Meter21.AppendChild(TInstantaneousCurrentR);
                ////ycurr/
       
                XmlAttribute attributecu1y = xml_doc.CreateAttribute("CODE");
                attributecu1y.Value = "P2-1-2-1-0";
                TInstantaneousCurrentY.Attributes.Append(attributecu1y);
                XmlAttribute attributecu2y = xml_doc.CreateAttribute("UNIT");
                attributecu2y.Value = "A";
                TInstantaneousCurrentY.Attributes.Append(attributecu2y);
                XmlAttribute attributecuy = xml_doc.CreateAttribute("VALUE");
                attributecuy.Value = InstantaneousCurrentY[j];
                TInstantaneousCurrentY.Attributes.Append(attributecuy);
                Meter21.AppendChild(TInstantaneousCurrentY);
                ///b
                XmlAttribute attributecu1b = xml_doc.CreateAttribute("CODE");
                attributecu1b.Value = "P2-1-3-1-0";
                TInstantaneousCurrentB.Attributes.Append(attributecu1b);
                XmlAttribute attributecu2b = xml_doc.CreateAttribute("UNIT");
                attributecu2b.Value = "A";
                TInstantaneousCurrentB.Attributes.Append(attributecu2b);
                XmlAttribute attributecub = xml_doc.CreateAttribute("VALUE");
                attributecub.Value = InstantaneousCurrentB[j];
                TInstantaneousCurrentB.Attributes.Append(attributecub);
                Meter21.AppendChild(TInstantaneousCurrentB);
                /////rvolkt//
                XmlAttribute attributev1r = xml_doc.CreateAttribute("CODE");
                attributev1r.Value = "P1-1-1-1-0";
                TInstantaneousVoltageR.Attributes.Append(attributev1r);
                XmlAttribute attributev2r = xml_doc.CreateAttribute("UNIT");
                attributev2r.Value = "V";
                TInstantaneousVoltageR.Attributes.Append(attributev2r);
                XmlAttribute attributevr = xml_doc.CreateAttribute("VALUE");
                attributevr.Value = InstantaneousVoltageR[j];
                TInstantaneousVoltageR.Attributes.Append(attributevr);
                Meter21.AppendChild(TInstantaneousVoltageR);

                ///yvolt//
                XmlAttribute attributev1y = xml_doc.CreateAttribute("CODE");
                attributev1y.Value = "P1-1-2-1-0";
                TInstantaneousVoltageY.Attributes.Append(attributev1y);
                XmlAttribute attributev2y = xml_doc.CreateAttribute("UNIT");
                attributev2y.Value = "V";
                TInstantaneousVoltageY.Attributes.Append(attributev2y);
                XmlAttribute attributevy = xml_doc.CreateAttribute("VALUE");
                attributevy.Value = InstantaneousVoltageY[j];
                TInstantaneousVoltageY.Attributes.Append(attributevy);
                Meter21.AppendChild(TInstantaneousVoltageY);
                ///bvolt
     
                XmlAttribute attributev1b = xml_doc.CreateAttribute("CODE");
                attributev1b.Value = "P1-1-3-1-0";
                TInstantaneousVoltageB.Attributes.Append(attributev1b);
                XmlAttribute attributev2b = xml_doc.CreateAttribute("UNIT");
                attributev2b.Value = "V";
                TInstantaneousVoltageB.Attributes.Append(attributev2b);
                XmlAttribute attributevb = xml_doc.CreateAttribute("VALUE");
                attributevb.Value = InstantaneousVoltageB[j];
                TInstantaneousVoltageB.Attributes.Append(attributevb);
                Meter21.AppendChild(TInstantaneousVoltageB);

                XmlAttribute attributev1 = xml_doc.CreateAttribute("CODE");
                attributev1.Value = "P1-1-4-1-0";
                TInstantaneousVoltage.Attributes.Append(attributev1);
                XmlAttribute attributev2 = xml_doc.CreateAttribute("UNIT");
                attributev2.Value = "V";
                TInstantaneousVoltage.Attributes.Append(attributev2);
                XmlAttribute attributev = xml_doc.CreateAttribute("VALUE");
                attributev.Value = InstantaneousVoltage[j];
                TInstantaneousVoltage.Attributes.Append(attributev);
                Meter21.AppendChild(TInstantaneousVoltage);

                XmlAttribute attributecu1 = xml_doc.CreateAttribute("CODE");
                attributecu1.Value = "P2-1-4-1-0";
                TInstantaneousCurrent.Attributes.Append(attributecu1);
                XmlAttribute attributecu2 = xml_doc.CreateAttribute("UNIT");
                attributecu2.Value = "A";
                TInstantaneousCurrent.Attributes.Append(attributecu2);
                XmlAttribute attributecu = xml_doc.CreateAttribute("VALUE");
                attributecu.Value = InstantaneousCurrent[j];
                TInstantaneousCurrent.Attributes.Append(attributecu);
                Meter21.AppendChild(TInstantaneousCurrent);
              ///r
                XmlAttribute attributepf1r = xml_doc.CreateAttribute("CODE");
                attributepf1r.Value = "P4-1-1-0-0";
                TInstantaneousPowerFactorR.Attributes.Append(attributepf1r);
                XmlAttribute attributepf2r = xml_doc.CreateAttribute("UNIT");
                attributepf2r.Value = "";
                TInstantaneousPowerFactorR.Attributes.Append(attributepf2r);
                XmlAttribute attributepfr = xml_doc.CreateAttribute("VALUE");
                attributepfr.Value = InstantaneousPowerFactorR[j];
                TInstantaneousPowerFactorR.Attributes.Append(attributepfr);
                Meter21.AppendChild(TInstantaneousPowerFactorR);
             ///y
                XmlAttribute attributepf1y = xml_doc.CreateAttribute("CODE");
                attributepf1y.Value = "P4-1-1-1-0";
                TInstantaneousPowerFactorY.Attributes.Append(attributepf1y);
                XmlAttribute attributepf2y = xml_doc.CreateAttribute("UNIT");
                attributepf2y.Value = "";
                TInstantaneousPowerFactorY.Attributes.Append(attributepf2y);
                XmlAttribute attributepfy = xml_doc.CreateAttribute("VALUE");
                attributepfy.Value = InstantaneousPowerFactorY[j];
                TInstantaneousPowerFactorY.Attributes.Append(attributepfy);
                Meter21.AppendChild(TInstantaneousPowerFactorY);
                //b
                XmlAttribute attributepf1b = xml_doc.CreateAttribute("CODE");
                attributepf1b.Value = "P4-1-1-2-0";
                TInstantaneousPowerFactorB.Attributes.Append(attributepf1b);
                XmlAttribute attributepf2b = xml_doc.CreateAttribute("UNIT");
                attributepf2b.Value = "";
                TInstantaneousPowerFactorB.Attributes.Append(attributepf2b);
                XmlAttribute attributepfb = xml_doc.CreateAttribute("VALUE");
                attributepfb.Value = InstantaneousPowerFactorB[j];
                TInstantaneousPowerFactorB.Attributes.Append(attributepfb);

                Meter21.AppendChild(TInstantaneousPowerFactorB);
                //kvarhlag
                XmlAttribute attributekvarhlag = xml_doc.CreateAttribute("CODE");
                attributekvarhlag.Value = "P7-2-13-2-0";
                TInstantaneouskvarhlag.Attributes.Append(attributekvarhlag);
                XmlAttribute attributekvarhlag1 = xml_doc.CreateAttribute("UNIT");
                attributekvarhlag1.Value = "";
                TInstantaneouskvarhlag.Attributes.Append(attributekvarhlag1);
                XmlAttribute attributekvarhlag2 = xml_doc.CreateAttribute("VALUE");
                attributekvarhlag2.Value = InstantaneousKvarhLag[j];
                TInstantaneouskvarhlag.Attributes.Append(attributekvarhlag2);

                Meter21.AppendChild(TInstantaneouskvarhlag);
                //kvarhlead
                XmlAttribute attributekvarhlead = xml_doc.CreateAttribute("CODE");
                attributekvarhlead.Value = "P7-2-13-2-0";
                TInstantaneouskvarhlead.Attributes.Append(attributekvarhlead);
                XmlAttribute attributekvarhlead1 = xml_doc.CreateAttribute("UNIT");
                attributekvarhlead1.Value = "";
                TInstantaneouskvarhlead.Attributes.Append(attributekvarhlead1);
                XmlAttribute attributekvarhlead2 = xml_doc.CreateAttribute("VALUE");
                attributekvarhlead2.Value = InstantaneousKvarhLead[j];
                TInstantaneouskvarhlead.Attributes.Append(attributekvarhlead2);

                Meter21.AppendChild(TInstantaneouskvarhlead);

                XmlAttribute attributel1 = xml_doc.CreateAttribute("CODE");
                attributel1.Value = "P3-1-1-1-0";
                TInstantaneousLoad.Attributes.Append(attributel1);
                XmlAttribute attributel2 = xml_doc.CreateAttribute("UNIT");
                attributel2.Value = "";
                TInstantaneousLoad.Attributes.Append(attributel2);
                XmlAttribute attributel = xml_doc.CreateAttribute("VALUE");
                attributel.Value = InstantaneousLoad[j];
                TInstantaneousLoad.Attributes.Append(attributel);
                Meter21.AppendChild(TInstantaneousLoad);

                XmlAttribute attributekw2 = xml_doc.CreateAttribute("CODE");
                attributekw2.Value = "P7-1-13-2-0";
                TInstantaneouskwh.Attributes.Append(attributekw2);
                XmlAttribute attributekw = xml_doc.CreateAttribute("UNIT");
                attributekw.Value = "k";
                TInstantaneouskwh.Attributes.Append(attributekw);
                XmlAttribute attributekw1 = xml_doc.CreateAttribute("VALUE");
                attributekw1.Value = instkwh[j];
                TInstantaneouskwh.Attributes.Append(attributekw1);
                Meter21.AppendChild(TInstantaneouskwh);

                XmlAttribute attributefrq2 = xml_doc.CreateAttribute("CODE");
                attributefrq2.Value = "P9-1-0-0-0";
                TInstantaneousfreq.Attributes.Append(attributefrq2);
                XmlAttribute attributefrq = xml_doc.CreateAttribute("UNIT");
                attributefrq.Value = "Hz";
                TInstantaneousfreq.Attributes.Append(attributefrq);
                XmlAttribute attributefrq1 = xml_doc.CreateAttribute("VALUE");
                attributefrq1.Value = frq[j];
                TInstantaneousfreq.Attributes.Append(attributefrq1);
                Meter21.AppendChild(TInstantaneousfreq);

                Meter.AppendChild(Meter21);
                //if(Tempkwh_prsnt!="0.00")
                ///d3-00
                XmlAttribute attributert = xml_doc.CreateAttribute("DATETIME");
                attributert.Value = RTC[j];
                prsntrtc.Attributes.Append(attributert);
                XmlAttribute attribute1rt = xml_doc.CreateAttribute("MECHANSIM");
                attribute1rt.Value = "";
                prsntrtc.Attributes.Append(attribute1rt);
                //Meter31.AppendChild(prsntrtc);
                Meter31.AppendChild(prsntrtc);
                XmlAttribute attributert2 = xml_doc.CreateAttribute("DATETIME");
                attributert2.Value = prntdate;
                prsntrtc2.Attributes.Append(attributert2);
                XmlAttribute attribute1rt2 = xml_doc.CreateAttribute("MECHANSIM");
                attribute1rt2.Value = "AUTO";
                prsntrtc2.Attributes.Append(attribute1rt2);
                prsntrtc.AppendChild(prsntrtc2);
                ///d3-00///
                ///presntkwh///
                ///
                XmlAttribute attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                attributeprkwh2.Value = "P7-1-5-0-0";
                Tempkwh_prsnt.Attributes.Append(attributeprkwh2);
                XmlAttribute attributeprkwh = xml_doc.CreateAttribute("UNIT");
                attributeprkwh.Value = "k";
                Tempkwh_prsnt.Attributes.Append(attributeprkwh);
                XmlAttribute attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                //  attributeprkwh1.Value = tempkwh ;
                if (kwh.Length > 0 && kwh[kh] != "")
                {
                    attributeprkwh1.Value = kwh[kh];
                }
                else
                {
                    attributeprkwh1.Value = "0.00";
                }
                Tempkwh_prsnt.Attributes.Append(attributeprkwh1);
                prsntrtc.AppendChild(Tempkwh_prsnt);
                ///tod1kwh///
                XmlAttribute attributeprkwhtod121 = xml_doc.CreateAttribute("TOD");
                attributeprkwhtod121.Value = "1";
                Temptod1kwh_prsnt.Attributes.Append(attributeprkwhtod121);
                XmlAttribute attributeprkwhtod12 = xml_doc.CreateAttribute("PARAMCODE");
                attributeprkwhtod12.Value = "P7-1-18-0-0";
                Temptod1kwh_prsnt.Attributes.Append(attributeprkwhtod12);
                XmlAttribute attributeprkwhtod1 = xml_doc.CreateAttribute("UNIT");
                attributeprkwhtod1.Value = "k";
                Temptod1kwh_prsnt.Attributes.Append(attributeprkwhtod1);
                XmlAttribute attributeprkwhtod11 = xml_doc.CreateAttribute("VALUE");
                //  attributeprkwhtod11.Value = temptod1kwh;
                if (tod1kwh.Length > 0 && tod1kwh[kh] != "")
                {
                    attributeprkwhtod11.Value = tod1kwh[0];
                }
                else
                {
                    attributeprkwhtod11.Value = "0.00";
                }
                Temptod1kwh_prsnt.Attributes.Append(attributeprkwhtod11);
                prsntrtc.AppendChild(Temptod1kwh_prsnt);
                //tod2kwh////
                XmlAttribute attributeprkwhtod221 = xml_doc.CreateAttribute("TOD");
                attributeprkwhtod221.Value = "2";
                Temptod2kwh_prsnt.Attributes.Append(attributeprkwhtod221);
                XmlAttribute attributeprkwhtod22 = xml_doc.CreateAttribute("PARAMCODE");
                attributeprkwhtod22.Value = "P7-1-19-0-0";
                Temptod2kwh_prsnt.Attributes.Append(attributeprkwhtod22);
                XmlAttribute attributeprkwhtod2 = xml_doc.CreateAttribute("UNIT");
                attributeprkwhtod2.Value = "k";
                Temptod2kwh_prsnt.Attributes.Append(attributeprkwhtod2);
                XmlAttribute attributeprkwhtod21 = xml_doc.CreateAttribute("VALUE");
                // attributeprkwhtod21.Value = temptod2kwh;
                if (tod2kwh.Length > 0 && tod2kwh[kh] != "")
                {
                    attributeprkwhtod21.Value = tod2kwh[kh];
                }
                else
                {
                    attributeprkwhtod21.Value = "0.00";
                }
                Temptod2kwh_prsnt.Attributes.Append(attributeprkwhtod21);
                prsntrtc.AppendChild(Temptod2kwh_prsnt);
                ///tod3kwh///
                XmlAttribute attributeprkwhtod321 = xml_doc.CreateAttribute("TOD");
                attributeprkwhtod321.Value = "3";
                Temptod3kwh_prsnt.Attributes.Append(attributeprkwhtod321);
                XmlAttribute attributeprkwhtod32 = xml_doc.CreateAttribute("PARAMCODE");
                attributeprkwhtod32.Value = "P7-1-19-0-0";
                Temptod3kwh_prsnt.Attributes.Append(attributeprkwhtod32);
                XmlAttribute attributeprkwhtod3 = xml_doc.CreateAttribute("UNIT");
                attributeprkwhtod3.Value = "k";
                Temptod3kwh_prsnt.Attributes.Append(attributeprkwhtod3);
                XmlAttribute attributeprkwhtod31 = xml_doc.CreateAttribute("VALUE");
                // attributeprkwhtod21.Value = temptod2kwh;
                if (tod3kwh.Length > 0 && tod3kwh[kh] != "")
                {
                    attributeprkwhtod31.Value = tod3kwh[kh];
                }
                else
                {
                    attributeprkwhtod31.Value = "0.00";
                }
                Temptod3kwh_prsnt.Attributes.Append(attributeprkwhtod31);
                prsntrtc.AppendChild(Temptod3kwh_prsnt);
                ///tod4kwh///
                XmlAttribute attributeprkwhtod421 = xml_doc.CreateAttribute("TOD");
                attributeprkwhtod421.Value = "4";
                Temptod4kwh_prsnt.Attributes.Append(attributeprkwhtod421);
                XmlAttribute attributeprkwhtod42 = xml_doc.CreateAttribute("PARAMCODE");
                attributeprkwhtod42.Value = "P7-1-19-0-0";
                Temptod4kwh_prsnt.Attributes.Append(attributeprkwhtod42);
                XmlAttribute attributeprkwhtod4 = xml_doc.CreateAttribute("UNIT");
                attributeprkwhtod4.Value = "k";
                Temptod4kwh_prsnt.Attributes.Append(attributeprkwhtod4);
                XmlAttribute attributeprkwhtod41 = xml_doc.CreateAttribute("VALUE");
                // attributeprkwhtod21.Value = temptod2kwh;
                if (tod4kwh.Length > 0 && tod4kwh[kh] != "")
                {
                    attributeprkwhtod41.Value = tod4kwh[kh];
                }
                else
                {
                    attributeprkwhtod41.Value = "0.00";
                }
                Temptod4kwh_prsnt.Attributes.Append(attributeprkwhtod41);
                prsntrtc.AppendChild(Temptod4kwh_prsnt);
                ////tod5kwh//
                XmlAttribute attributeprkwhtod521 = xml_doc.CreateAttribute("TOD");
                attributeprkwhtod521.Value = "5";
                Temptod5kwh_prsnt.Attributes.Append(attributeprkwhtod521);
                XmlAttribute attributeprkwhtod52 = xml_doc.CreateAttribute("PARAMCODE");
                attributeprkwhtod52.Value = "P7-1-19-0-0";
                Temptod5kwh_prsnt.Attributes.Append(attributeprkwhtod52);
                XmlAttribute attributeprkwhtod5 = xml_doc.CreateAttribute("UNIT");
                attributeprkwhtod5.Value = "k";
                Temptod5kwh_prsnt.Attributes.Append(attributeprkwhtod5);
                XmlAttribute attributeprkwhtod51 = xml_doc.CreateAttribute("VALUE");
                // attributeprkwhtod21.Value = temptod2kwh;
                if (tod5kwh.Length > 0 && tod5kwh[kh] != "")
                {
                    attributeprkwhtod51.Value = tod5kwh[kh];
                }
                else
                {
                    attributeprkwhtod51.Value = "0.00";
                }
                Temptod5kwh_prsnt.Attributes.Append(attributeprkwhtod51);
                prsntrtc.AppendChild(Temptod5kwh_prsnt);
                //tod6kwh//
                XmlAttribute attributeprkwhtod621 = xml_doc.CreateAttribute("TOD");
                attributeprkwhtod621.Value = "6";
                Temptod6kwh_prsnt.Attributes.Append(attributeprkwhtod621);
                XmlAttribute attributeprkwhtod62 = xml_doc.CreateAttribute("PARAMCODE");
                attributeprkwhtod62.Value = "P7-1-19-0-0";
                Temptod6kwh_prsnt.Attributes.Append(attributeprkwhtod62);
                XmlAttribute attributeprkwhtod6 = xml_doc.CreateAttribute("UNIT");
                attributeprkwhtod6.Value = "k";
                Temptod6kwh_prsnt.Attributes.Append(attributeprkwhtod6);
                XmlAttribute attributeprkwhtod61 = xml_doc.CreateAttribute("VALUE");
                // attributeprkwhtod21.Value = temptod2kwh;
                if (tod6kwh.Length > 0 && tod6kwh[kh] != "")
                {
                    attributeprkwhtod61.Value = tod6kwh[kh];
                }
                else
                {
                    attributeprkwhtod61.Value = "0.00";
                }
                Temptod6kwh_prsnt.Attributes.Append(attributeprkwhtod61);
                prsntrtc.AppendChild(Temptod6kwh_prsnt);
                ////prsmd////
                XmlAttribute attributeprmdd2 = xml_doc.CreateAttribute("OCCDATE");
                string[] hh1 = new string[0];

                hh1 = md[kh].Split(',');
                if (hh1[1] != "00/00/00 00:00:00")
                {
                    attributeprmdd2.Value = hh1[1];
                }
                else
                {
                    attributeprmdd2.Value = "00/00/00 00:00:00";
                }
                Tempmd_prsnt.Attributes.Append(attributeprmdd2);
                XmlAttribute attributeprmd2 = xml_doc.CreateAttribute("PARAMCODE");
                attributeprmd2.Value = "P7-4-6-18-0";
                Tempmd_prsnt.Attributes.Append(attributeprmd2);
                XmlAttribute attributeprmd = xml_doc.CreateAttribute("UNIT");
                attributeprmd.Value = "k";
                Tempmd_prsnt.Attributes.Append(attributeprmd);
                XmlAttribute attributeprmd1 = xml_doc.CreateAttribute("VALUE");
                // attributeprmd1.Value = prsmd;
                hh1 = new string[0];


                hh1 = md[kh].Split(',');
                if (md[kh] != "")
                //  if (md[0].Substring(0, h).Length > 0 && md[0].Substring(0, h) != "")
                {
                    attributeprmd1.Value = md[kh];
                }
                else
                {
                    attributeprmd1.Value = "0";
                }
                Tempmd_prsnt.Attributes.Append(attributeprmd1);
                prsntrtc.AppendChild(Tempmd_prsnt);
                ///tod1md///
                XmlAttribute attributetod1mdd2 = xml_doc.CreateAttribute("OCCDATE");
                hh1 = new string[0];

                if (tod1md.Length > 0 && tod1md[kh] != "")
                {
                    hh1 = tod1md[kh].Split(',');
                    if (hh1[1] != "00/00/00 00:00:00")
                    {
                        attributetod1mdd2.Value = hh1[1];
                    }
                    else
                    {
                        attributetod1mdd2.Value = "00/00/00 00:00:00";
                    }
                }
                else
                {
                    attributetod1mdd2.Value = "00/00/00 00:00:00";
                }
                Temptod1md_prsnt.Attributes.Append(attributetod1mdd2);
                XmlAttribute attributeprmdtod121 = xml_doc.CreateAttribute("TOD");
                attributeprmdtod121.Value = "1";
                Temptod1md_prsnt.Attributes.Append(attributeprmdtod121);
                XmlAttribute attributetod1mdd21 = xml_doc.CreateAttribute("PARAMCODE");
                attributetod1mdd21.Value = "P7-4-6-18-0";
                Temptod1md_prsnt.Attributes.Append(attributetod1mdd21);
                XmlAttribute attributetod1mdd = xml_doc.CreateAttribute("UNIT");
                attributetod1mdd.Value = "k";
                Temptod1md_prsnt.Attributes.Append(attributetod1mdd);
                XmlAttribute attributetod1mdd1 = xml_doc.CreateAttribute("VALUE");
                //  attributetod1mdd1.Value = temptod1md;
                hh1 = new string[0];

                if (tod1md.Length > 0 && tod1md[kh] != "")
                {
                    hh1 = tod1md[kh].Split(',');
                    if (hh1[0] != "")
                    {
                        attributetod1mdd1.Value = hh1[0];
                    }
                    else
                    {
                        attributetod1mdd1.Value = "0";
                    }
                }
                else
                {
                    attributetod1mdd1.Value = "0";
                }
                Temptod1md_prsnt.Attributes.Append(attributetod1mdd1);
                prsntrtc.AppendChild(Temptod1md_prsnt);
                ////tod2md
                XmlAttribute attributetod2mdd2 = xml_doc.CreateAttribute("OCCDATE");
                hh1 = new string[0];

                if (tod2md.Length > 0 && tod2md[kh] != "")
                {
                hh1 = tod2md[kh].Split(',');
                if (hh1[1] != "00/00/00 00:00:00")
                {
                    attributetod2mdd2.Value = hh1[1];
                }
                else
                {
                    attributetod2mdd2.Value = "00/00/00 00:00:00";
                }
                 }
                else
                {
                    attributetod2mdd2.Value = "00/00/00 00:00:00";
                }

                Temptod2md_prsnt.Attributes.Append(attributetod2mdd2);
                XmlAttribute attributeprmdtod221 = xml_doc.CreateAttribute("TOD");
                attributeprmdtod221.Value = "2";
                Temptod2md_prsnt.Attributes.Append(attributeprmdtod221);
                XmlAttribute attributetod2mdd21 = xml_doc.CreateAttribute("PARAMCODE");
                attributetod2mdd21.Value = "P7-4-6-18-0";
                Temptod2md_prsnt.Attributes.Append(attributetod2mdd21);
                XmlAttribute attributetod2mdd = xml_doc.CreateAttribute("UNIT");
                attributetod2mdd.Value = "k";
                Temptod2md_prsnt.Attributes.Append(attributetod2mdd);
                XmlAttribute attributetod2mdd1 = xml_doc.CreateAttribute("VALUE");
                //   attributetod2mdd1.Value = temptod2md;
                hh1 = new string[0];

                if (tod2md.Length > 0 && tod2md[kh] != "")
                {
                hh1 = tod2md[kh].Split(',');
                if (hh1[0] != "")
                {
                    attributetod2mdd1.Value = hh1[0];
                }
                else
                {
                    attributetod2mdd1.Value = "0";
                }
                }
                else
                {
                    attributetod2mdd1.Value = "0";
                }

                Temptod2md_prsnt.Attributes.Append(attributetod2mdd1);
                prsntrtc.AppendChild(Temptod2md_prsnt);
                ///tod3md//
                XmlAttribute attributetod3mdd2 = xml_doc.CreateAttribute("OCCDATE");
                hh1 = new string[0];

                if (tod3md.Length > 0 && tod3md[kh] != "")
                {
                hh1 = tod3md[kh].Split(',');
                if (hh1[1] != "00/00/00 00:00:00")
                {
                    attributetod3mdd2.Value = hh1[1];
                }
                else
                {
                    attributetod3mdd2.Value = "00/00/00 00:00:00";
                }
                }
                else
                {
                    attributetod3mdd2.Value = "00/00/00 00:00:00";
                }

                Temptod3md_prsnt.Attributes.Append(attributetod3mdd2);
                XmlAttribute attributeprmdtod321 = xml_doc.CreateAttribute("TOD");
                attributeprmdtod321.Value = "3";
                Temptod3md_prsnt.Attributes.Append(attributeprmdtod321);
                XmlAttribute attributetod3mdd21 = xml_doc.CreateAttribute("PARAMCODE");
                attributetod3mdd21.Value = "P7-4-6-18-0";
                Temptod3md_prsnt.Attributes.Append(attributetod3mdd21);
                XmlAttribute attributetod3mdd = xml_doc.CreateAttribute("UNIT");
                attributetod3mdd.Value = "k";
                Temptod3md_prsnt.Attributes.Append(attributetod3mdd);
                XmlAttribute attributetod3mdd1 = xml_doc.CreateAttribute("VALUE");
                //   attributetod2mdd1.Value = temptod2md;
                hh1 = new string[0];

                if (tod3md.Length > 0 && tod3md[kh] != "")
                {
                hh1 = tod3md[kh].Split(',');
                if (hh1[0] != "")
                {
                    attributetod3mdd1.Value = hh1[0];
                }
                else
                {
                    attributetod3mdd1.Value = "0";
                }
                }
                else
                {
                    attributetod3mdd1.Value = "0";
                }
                Temptod3md_prsnt.Attributes.Append(attributetod3mdd1);
                prsntrtc.AppendChild(Temptod3md_prsnt);
                ///tod4md
                attributetod3mdd2 = xml_doc.CreateAttribute("OCCDATE");
                hh1 = new string[0];

                if (tod4md.Length > 0 && tod4md[kh] != "")
                {
                hh1 = tod4md[kh].Split(',');
                if (hh1[1] != "00/00/00 00:00:00")
                {
                    attributetod3mdd2.Value = hh1[1];
                }
                else
                {
                    attributetod3mdd2.Value = "00/00/00 00:00:00";
                }
                }
                else
                {
                    attributetod3mdd2.Value = "00/00/00 00:00:00";
                }
                Temptod4md_prsnt.Attributes.Append(attributetod3mdd2);
                attributeprmdtod321 = xml_doc.CreateAttribute("TOD");
                attributeprmdtod321.Value = "4";
                Temptod4md_prsnt.Attributes.Append(attributeprmdtod321);
                attributetod3mdd21 = xml_doc.CreateAttribute("PARAMCODE");
                attributetod3mdd21.Value = "P7-4-6-18-0";
                Temptod4md_prsnt.Attributes.Append(attributetod3mdd21);
                attributetod3mdd = xml_doc.CreateAttribute("UNIT");
                attributetod3mdd.Value = "k";
                Temptod4md_prsnt.Attributes.Append(attributetod3mdd);
                attributetod3mdd1 = xml_doc.CreateAttribute("VALUE");
                //   attributetod2mdd1.Value = temptod2md;
                hh1 = new string[0];

                if (tod4md.Length > 0 && tod4md[kh] != "")
                {
                hh1 = tod4md[kh].Split(',');
                if (hh1[0] != "")
                {
                    attributetod3mdd1.Value = hh1[0];
                }
                else
                {
                    attributetod3mdd1.Value = "0";
                }
                 }
                else
                {
                    attributetod3mdd1.Value = "0";
                }
                Temptod4md_prsnt.Attributes.Append(attributetod3mdd1);
                prsntrtc.AppendChild(Temptod4md_prsnt);
                ///tod5md////
                attributetod3mdd2 = xml_doc.CreateAttribute("OCCDATE");
                hh1 = new string[0];

                if (tod5md.Length > 0 && tod5md[kh] != "")
                {
                hh1 = tod5md[kh].Split(',');
                if (hh1[1] != "00/00/00 00:00:00")
                {
                    attributetod3mdd2.Value = hh1[1];
                }
                else
                {
                    attributetod3mdd2.Value = "00/00/00 00:00:00";
                }
                 }
                else
                {
                    attributetod3mdd2.Value = "00/00/00 00:00:00";
                }
                Temptod5md_prsnt.Attributes.Append(attributetod3mdd2);
                attributeprmdtod321 = xml_doc.CreateAttribute("TOD");
                attributeprmdtod321.Value = "5";
                Temptod5md_prsnt.Attributes.Append(attributeprmdtod321);
                attributetod3mdd21 = xml_doc.CreateAttribute("PARAMCODE");
                attributetod3mdd21.Value = "P7-4-6-18-0";
                Temptod5md_prsnt.Attributes.Append(attributetod3mdd21);
                attributetod3mdd = xml_doc.CreateAttribute("UNIT");
                attributetod3mdd.Value = "k";
                Temptod5md_prsnt.Attributes.Append(attributetod3mdd);
                attributetod3mdd1 = xml_doc.CreateAttribute("VALUE");
                //   attributetod2mdd1.Value = temptod2md;
                hh1 = new string[0];

                if (tod5md.Length > 0 && tod5md[kh] != "")
                {
                    hh1 = tod5md[kh].Split(',');
                    if (hh1[0] != "")
                    {
                        attributetod3mdd1.Value = hh1[0];
                    }
                    else
                    {
                        attributetod3mdd1.Value = "0";
                    }
                }
                else
                {
                    attributetod3mdd1.Value = "0";
                }
                Temptod5md_prsnt.Attributes.Append(attributetod3mdd1);
                prsntrtc.AppendChild(Temptod5md_prsnt);
                ///tod6md
                attributetod3mdd2 = xml_doc.CreateAttribute("OCCDATE");
                hh1 = new string[0];
                if (tod6md.Length > 0 && tod6md[kh] != "")
                {

                hh1 = tod6md[kh].Split(',');
                if (hh1[1] != "00/00/00 00:00:00")
                {
                    attributetod3mdd2.Value = hh1[1];
                }
                else
                {
                    attributetod3mdd2.Value = "00/00/00 00:00:00";
                }
            }
                else
                {
                    attributetod3mdd2.Value = "00/00/00 00:00:00";
                }
                Temptod6md_prsnt.Attributes.Append(attributetod3mdd2);
                attributeprmdtod321 = xml_doc.CreateAttribute("TOD");
                attributeprmdtod321.Value = "6";
                Temptod6md_prsnt.Attributes.Append(attributeprmdtod321);
                attributetod3mdd21 = xml_doc.CreateAttribute("PARAMCODE");
                attributetod3mdd21.Value = "P7-4-6-18-0";
                Temptod6md_prsnt.Attributes.Append(attributetod3mdd21);
                attributetod3mdd = xml_doc.CreateAttribute("UNIT");
                attributetod3mdd.Value = "k";
                Temptod6md_prsnt.Attributes.Append(attributetod3mdd);
                attributetod3mdd1 = xml_doc.CreateAttribute("VALUE");
                //   attributetod2mdd1.Value = temptod2md;
                hh1 = new string[0];

                if (tod6md.Length > 0 && tod6md[kh] != "")
                {

                hh1 = tod6md[kh].Split(',');
                if (hh1[0] != "")
                {
                    attributetod3mdd1.Value = hh1[0];
                }
                else
                {
                    attributetod3mdd1.Value = "0";
                }
                }
                else
                {
                    attributetod3mdd1.Value = "0";
                }
                Temptod6md_prsnt.Attributes.Append(attributetod3mdd1);
                prsntrtc.AppendChild(Temptod6md_prsnt);
                ///d3-01
                if (md.Length > 1 && md[1] != "")
                {

                    attributert = xml_doc.CreateAttribute("DATETIME");
                    hh1 = new string[0];


                    hh1 = md[kh].Split(',');
                    if (hh1[1] != "00/00/00 00:00:00")
                    {
                        attributert.Value = hh1[1];
                    }
                    else
                    {
                        attributert.Value = "00/00/00 00:00:00";
                    }
                    //  attributert.Value = md[0].Substring(h,8)+"00:00";
                    h1rtc.Attributes.Append(attributert);
                    attribute1rt = xml_doc.CreateAttribute("MECHANSIM");
                    attribute1rt.Value = "AUTO";
                    h1rtc.Attributes.Append(attribute1rt);
                    //Meter31.AppendChild(prsntrtc);
                    Meter31.AppendChild(h1rtc);
                    attributert2 = xml_doc.CreateAttribute("DATETIME");
                    hh1 = new string[0];


                    hh1 = md[kh+1].Split(',');
                    if (hh1[1] != "00/00/00 00:00:00")
                    {
                        attributert2.Value = hh1[1];
                    }
                    else
                    {
                        attributert2.Value = "00/00/00 00:00:00";
                    }
                    //   attributert2.Value = md[1].Substring(h, 8) + "00:00"; ;
                    h1rtc2.Attributes.Append(attributert2);
                    attribute1rt2 = xml_doc.CreateAttribute("MECHANSIM");
                    attribute1rt2.Value = "AUTO";
                    h1rtc2.Attributes.Append(attribute1rt2);
                    h1rtc.AppendChild(h1rtc2);

                    ///d3-01///
                    /// XmlAttribute attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                    attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                    attributeprkwh2.Value = "P7-1-5-0-0";
                    TempkWh_H1.Attributes.Append(attributeprkwh2);
                    attributeprkwh = xml_doc.CreateAttribute("UNIT");
                    attributeprkwh.Value = "k";
                    TempkWh_H1.Attributes.Append(attributeprkwh);
                    attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                    // attributeprkwh1.Value = tempkwhh1 ;
                    if (kwh[kh+1].Length > 0 && kwh[kh+1] != "")
                    {
                        attributeprkwh1.Value = kwh[kh+1];
                    }
                    else
                    {
                        attributeprkwh1.Value = "0.00";
                    }
                    TempkWh_H1.Attributes.Append(attributeprkwh1);
                    h1rtc.AppendChild(TempkWh_H1);
                    ///tod1kwh
                    attributeprkwhtod121 = xml_doc.CreateAttribute("TOD");
                    attributeprkwhtod121.Value = "1";
                    Temptod1kwh_h1.Attributes.Append(attributeprkwhtod121);
                    attributeprkwhtod12 = xml_doc.CreateAttribute("PARAMCODE");
                    attributeprkwhtod12.Value = "P7-1-18-0-0";
                    Temptod1kwh_h1.Attributes.Append(attributeprkwhtod12);
                    attributeprkwhtod1 = xml_doc.CreateAttribute("UNIT");
                    attributeprkwhtod1.Value = "k";
                    Temptod1kwh_h1.Attributes.Append(attributeprkwhtod1);
                    attributeprkwhtod11 = xml_doc.CreateAttribute("VALUE");
                    // attributeprkwhtod11.Value = temptod1kwhh1;
                    if (tod1kwh[kh+1].Length > 0 && tod1kwh[kh+1] != "")
                    {
                        attributeprkwhtod11.Value = tod1kwh[kh+1];
                    }
                    else
                    {
                        attributeprkwhtod11.Value = "0.00";
                    }
                    Temptod1kwh_h1.Attributes.Append(attributeprkwhtod11);
                    h1rtc.AppendChild(Temptod1kwh_h1);
                    ///tod2kwh
                    attributeprkwhtod121 = xml_doc.CreateAttribute("TOD");
                    attributeprkwhtod121.Value = "2";
                    Temptod2kwh_h1.Attributes.Append(attributeprkwhtod121);
                    attributeprkwhtod12 = xml_doc.CreateAttribute("PARAMCODE");
                    attributeprkwhtod12.Value = "P7-1-18-0-0";
                    Temptod2kwh_h1.Attributes.Append(attributeprkwhtod12);
                    attributeprkwhtod1 = xml_doc.CreateAttribute("UNIT");
                    attributeprkwhtod1.Value = "k";
                    Temptod2kwh_h1.Attributes.Append(attributeprkwhtod1);
                    attributeprkwhtod11 = xml_doc.CreateAttribute("VALUE");
                    // attributeprkwhtod11.Value = temptod2kwhh1;
                    attributeprkwhtod11.Value = tod2kwh[1];
                    Temptod2kwh_h1.Attributes.Append(attributeprkwhtod11);
                    h1rtc.AppendChild(Temptod2kwh_h1);
                    ///tod3kwh
                    attributeprkwhtod121 = xml_doc.CreateAttribute("TOD");
                    attributeprkwhtod121.Value = "3";
                    Temptod3kwh_h1.Attributes.Append(attributeprkwhtod121);
                    attributeprkwhtod12 = xml_doc.CreateAttribute("PARAMCODE");
                    attributeprkwhtod12.Value = "P7-1-18-0-0";
                    Temptod3kwh_h1.Attributes.Append(attributeprkwhtod12);
                    attributeprkwhtod1 = xml_doc.CreateAttribute("UNIT");
                    attributeprkwhtod1.Value = "k";
                    Temptod3kwh_h1.Attributes.Append(attributeprkwhtod1);
                    attributeprkwhtod11 = xml_doc.CreateAttribute("VALUE");
                    // attributeprkwhtod11.Value = temptod1kwhh1;
                    if (tod3kwh[kh+1].Length > 0 && tod3kwh[kh+1] != "")
                    {
                        attributeprkwhtod11.Value = tod3kwh[kh+1];
                    }
                    else
                    {
                        attributeprkwhtod11.Value = "0.00";
                    }
                    Temptod3kwh_h1.Attributes.Append(attributeprkwhtod11);
                    h1rtc.AppendChild(Temptod3kwh_h1);
                    ///tod4kwh
                    attributeprkwhtod121 = xml_doc.CreateAttribute("TOD");
                    attributeprkwhtod121.Value = "4";
                    Temptod4kwh_h1.Attributes.Append(attributeprkwhtod121);
                    attributeprkwhtod12 = xml_doc.CreateAttribute("PARAMCODE");
                    attributeprkwhtod12.Value = "P7-1-18-0-0";
                    Temptod4kwh_h1.Attributes.Append(attributeprkwhtod12);
                    attributeprkwhtod1 = xml_doc.CreateAttribute("UNIT");
                    attributeprkwhtod1.Value = "k";
                    Temptod4kwh_h1.Attributes.Append(attributeprkwhtod1);
                    attributeprkwhtod11 = xml_doc.CreateAttribute("VALUE");
                    // attributeprkwhtod11.Value = temptod2kwhh1;
                    if (tod4kwh[kh+1].Length > 0 && tod4kwh[kh+1] != "")
                    {
                        attributeprkwhtod11.Value = tod4kwh[kh+1];
                    }
                    else
                    {
                        attributeprkwhtod11.Value = "0.00";
                    }
                    Temptod4kwh_h1.Attributes.Append(attributeprkwhtod11);
                    h1rtc.AppendChild(Temptod4kwh_h1);
                    ///tod5kwh
                    attributeprkwhtod121 = xml_doc.CreateAttribute("TOD");
                    attributeprkwhtod121.Value = "5";
                    Temptod5kwh_h1.Attributes.Append(attributeprkwhtod121);
                    attributeprkwhtod12 = xml_doc.CreateAttribute("PARAMCODE");
                    attributeprkwhtod12.Value = "P7-1-18-0-0";
                    Temptod5kwh_h1.Attributes.Append(attributeprkwhtod12);
                    attributeprkwhtod1 = xml_doc.CreateAttribute("UNIT");
                    attributeprkwhtod1.Value = "k";
                    Temptod5kwh_h1.Attributes.Append(attributeprkwhtod1);
                    attributeprkwhtod11 = xml_doc.CreateAttribute("VALUE");
                    // attributeprkwhtod11.Value = temptod1kwhh1;
                    if (tod5kwh[kh+1].Length > 0 && tod5kwh[kh+1] != "")
                    {
                        attributeprkwhtod11.Value = tod5kwh[kh+1];
                    }
                    else
                    {
                        attributeprkwhtod11.Value = "0.00";
                    }
                    Temptod5kwh_h1.Attributes.Append(attributeprkwhtod11);
                    h1rtc.AppendChild(Temptod5kwh_h1);
                    ///tod6kwh
                    attributeprkwhtod121 = xml_doc.CreateAttribute("TOD");
                    attributeprkwhtod121.Value = "6";
                    Temptod6kwh_h1.Attributes.Append(attributeprkwhtod121);
                    attributeprkwhtod12 = xml_doc.CreateAttribute("PARAMCODE");
                    attributeprkwhtod12.Value = "P7-1-18-0-0";
                    Temptod6kwh_h1.Attributes.Append(attributeprkwhtod12);
                    attributeprkwhtod1 = xml_doc.CreateAttribute("UNIT");
                    attributeprkwhtod1.Value = "k";
                    Temptod6kwh_h1.Attributes.Append(attributeprkwhtod1);
                    attributeprkwhtod11 = xml_doc.CreateAttribute("VALUE");
                    // attributeprkwhtod11.Value = temptod2kwhh1;
                    if (tod6kwh[kh+1].Length > 0 && tod6kwh[kh+1] != "")
                    {
                        attributeprkwhtod11.Value = tod6kwh[kh+1];
                    }
                    else
                    {
                        attributeprkwhtod11.Value = "0.00";
                    }
                    Temptod6kwh_h1.Attributes.Append(attributeprkwhtod11);
                    h1rtc.AppendChild(Temptod6kwh_h1);

                    ///h1md
                    attributeprmdd2 = xml_doc.CreateAttribute("OCCDATE");
                    hh1 = new string[0];

                    try
                    {
                        hh1 = md[kh + 1].Split(',');
                        if (hh1[1] != "00/00/00 00:00:00")
                        {
                            attributeprmdd2.Value = hh1[1];
                        }
                        else
                        {
                            attributeprmdd2.Value = "00/00/00 00:00:00";
                        }
                    }
                    catch(Exception o)
                    {
                         attributeprmdd2.Value = "00/00/00 00:00:00";
                    }
                    //  attributeprmdd2.Value = md[1].Substring(h, 17);
                    Tempmd_H1.Attributes.Append(attributeprmdd2);
                    attributeprmd2 = xml_doc.CreateAttribute("PARAMCODE");
                    attributeprmd2.Value = "P7-4-6-18-0";
                    Tempmd_H1.Attributes.Append(attributeprmd2);
                    attributeprmd = xml_doc.CreateAttribute("UNIT");
                    attributeprmd.Value = "k";
                    Tempmd_H1.Attributes.Append(attributeprmd);
                    attributeprmd1 = xml_doc.CreateAttribute("VALUE");
                    //  attributeprmd1.Value = h1md;
                    hh1 = new string[0];

                    try
                    {
                        hh1 = md[kh + 1].Split(',');
                        if (hh1[0] != "")
                        //if (md[1].Substring(0, h).Length > 0 && md[1].Substring(0, h) != "")
                        {
                            attributeprmd1.Value = hh1[0];
                        }
                        else
                        {
                            attributeprmd1.Value = "0.00";
                        }
                    }
                    catch (Exception o)
                    {
                        attributeprmd1.Value = "0.00";
                    }
                    Tempmd_H1.Attributes.Append(attributeprmd1);
                    h1rtc.AppendChild(Tempmd_H1);
                    //tod1md//
                    attributetod1mdd2 = xml_doc.CreateAttribute("OCCDATE");
                    hh1 = new string[0];

                    try
                    {
                        hh1 = tod1md[kh + 1].Split(',');
                        if (hh1[1] != "00/00/00 00:00:00")
                        {
                            attributetod1mdd2.Value = hh1[1];
                        }
                        else
                        {
                            attributetod1mdd2.Value = "00/00/00 00:00:00";
                        }
                    }
                    catch (Exception o)
                    {
                        attributetod1mdd2.Value = "00/00/00 00:00:00";
                    }
                    Temptod1md_h1.Attributes.Append(attributetod1mdd2);
                    attributeprmdtod121 = xml_doc.CreateAttribute("TOD");
                    attributeprmdtod121.Value = "1";
                    Temptod1md_h1.Attributes.Append(attributeprmdtod121);
                    attributetod1mdd21 = xml_doc.CreateAttribute("PARAMCODE");
                    attributetod1mdd21.Value = "P7-4-6-18-0";
                    Temptod1md_h1.Attributes.Append(attributetod1mdd21);
                    attributetod1mdd = xml_doc.CreateAttribute("UNIT");
                    attributetod1mdd.Value = "k";
                    Temptod1md_h1.Attributes.Append(attributetod1mdd);
                    attributetod1mdd1 = xml_doc.CreateAttribute("VALUE");
                    // attributetod1mdd1.Value = temptod1mdh1;
                    hh1 = new string[0];

                    try
                    {
                        hh1 = tod1md[kh + 1].Split(',');
                        if (hh1[0] != "")
                        {
                            attributetod1mdd1.Value = hh1[0];
                        }
                        else
                        {
                            attributetod1mdd1.Value = "0";
                        }
                    }
                    catch (Exception o)
                    {
                        attributetod1mdd1.Value = "0";
                    }
                    Temptod1md_h1.Attributes.Append(attributetod1mdd1);
                    h1rtc.AppendChild(Temptod1md_h1);
                    ///tod2h1//
                    attributetod1mdd2 = xml_doc.CreateAttribute("OCCDATE");
                    hh1 = new string[0];

                    try
                    {
                        hh1 = tod2md[kh + 1].Split(',');
                        if (hh1[1] != "00/00/00 00:00:00")
                        {
                            attributetod1mdd2.Value = hh1[1];
                        }
                        else
                        {
                            attributetod1mdd2.Value = "00/00/00 00:00:00";
                        }
                    }
                    catch(Exception o)
                    {
                        attributetod1mdd2.Value = "00/00/00 00:00:00";
                    }
                    Temptod2md_h1.Attributes.Append(attributetod1mdd2);
                    attributeprmdtod121 = xml_doc.CreateAttribute("TOD");
                    attributeprmdtod121.Value = "2";
                    Temptod2md_h1.Attributes.Append(attributeprmdtod121);
                    attributetod1mdd21 = xml_doc.CreateAttribute("PARAMCODE");
                    attributetod1mdd21.Value = "P7-4-6-18-0";
                    Temptod2md_h1.Attributes.Append(attributetod1mdd21);
                    attributetod1mdd = xml_doc.CreateAttribute("UNIT");
                    attributetod1mdd.Value = "k";
                    Temptod2md_h1.Attributes.Append(attributetod1mdd);
                    attributetod1mdd1 = xml_doc.CreateAttribute("VALUE");
                    // attributetod1mdd1.Value = temptod2mdh1;
                    hh1 = new string[0];

                    try
                    {
                        hh1 = tod2md[kh + 1].Split(',');
                        if (hh1[0] != "")
                        {
                            attributetod1mdd1.Value = hh1[0];
                        }
                        else
                        {
                            attributetod1mdd1.Value = "0";
                        }
                    }
                    catch (Exception o)
                    {
                        attributetod1mdd1.Value = "0";
                    }
                    Temptod2md_h1.Attributes.Append(attributetod1mdd1);
                    h1rtc.AppendChild(Temptod2md_h1);
                    ////tod3md//
                    attributetod1mdd2 = xml_doc.CreateAttribute("OCCDATE");
                    hh1 = new string[0];

                    try
                    {
                        hh1 = tod3md[kh + 1].Split(',');
                        if (hh1[1] != "00/00/00 00:00:00")
                        {
                            attributetod1mdd2.Value = hh1[1];
                        }
                        else
                        {
                            attributetod1mdd2.Value = "00/00/00 00:00:00";
                        }
                    }
                    catch(Exception o)
                    {
                        attributetod1mdd2.Value = "00/00/00 00:00:00";
                    }
                    Temptod3md_h1.Attributes.Append(attributetod1mdd2);
                    attributeprmdtod121 = xml_doc.CreateAttribute("TOD");
                    attributeprmdtod121.Value = "3";
                    Temptod3md_h1.Attributes.Append(attributeprmdtod121);
                    attributetod1mdd21 = xml_doc.CreateAttribute("PARAMCODE");
                    attributetod1mdd21.Value = "P7-4-6-18-0";
                    Temptod3md_h1.Attributes.Append(attributetod1mdd21);
                    attributetod1mdd = xml_doc.CreateAttribute("UNIT");
                    attributetod1mdd.Value = "k";
                    Temptod3md_h1.Attributes.Append(attributetod1mdd);
                    attributetod1mdd1 = xml_doc.CreateAttribute("VALUE");
                    // attributetod1mdd1.Value = temptod1mdh1;
                    hh1 = new string[0];

                    try
                    {
                        hh1 = tod3md[kh + 1].Split(',');
                        if (hh1[0] != "")
                        {
                            attributetod1mdd1.Value = hh1[0];
                        }
                        else
                        {
                            attributetod1mdd1.Value = "0";
                        }
                    }
                    catch(Exception o)
                    {
                        attributetod1mdd1.Value = "0";
                    }
                    Temptod3md_h1.Attributes.Append(attributetod1mdd1);
                    h1rtc.AppendChild(Temptod3md_h1);
                    ///tod4h1//
                    attributetod1mdd2 = xml_doc.CreateAttribute("OCCDATE");
                    hh1 = new string[0];

                    try
                    {
                        hh1 = tod4md[kh + 1].Split(',');
                        if (hh1[1] != "00/00/00 00:00:00")
                        {
                            attributetod1mdd2.Value = hh1[1];
                        }
                        else
                        {
                            attributetod1mdd2.Value = "00/00/00 00:00:00";
                        }
                    }
                    catch (Exception o)
                    {
                        attributetod1mdd2.Value = "00/00/00 00:00:00";
                    }
                    Temptod4md_h1.Attributes.Append(attributetod1mdd2);
                    attributeprmdtod121 = xml_doc.CreateAttribute("TOD");
                    attributeprmdtod121.Value = "4";
                    Temptod4md_h1.Attributes.Append(attributeprmdtod121);
                    attributetod1mdd21 = xml_doc.CreateAttribute("PARAMCODE");
                    attributetod1mdd21.Value = "P7-4-6-18-0";
                    Temptod4md_h1.Attributes.Append(attributetod1mdd21);
                    attributetod1mdd = xml_doc.CreateAttribute("UNIT");
                    attributetod1mdd.Value = "k";
                    Temptod4md_h1.Attributes.Append(attributetod1mdd);
                    attributetod1mdd1 = xml_doc.CreateAttribute("VALUE");
                    // attributetod1mdd1.Value = temptod2mdh1;
                    hh1 = new string[0];

                    try
                    {
                        hh1 = tod4md[kh + 1].Split(',');
                        if (hh1[0] != "")
                        {
                            attributetod1mdd1.Value = hh1[0];
                        }
                        else
                        {
                            attributetod1mdd1.Value = "0";
                        }
                    }
                    catch (Exception o)
                    {
                        attributetod1mdd1.Value = "0";
                    }
                    Temptod4md_h1.Attributes.Append(attributetod1mdd1);
                    h1rtc.AppendChild(Temptod4md_h1);
                    ////tod5md//
                    attributetod1mdd2 = xml_doc.CreateAttribute("OCCDATE");
                    hh1 = new string[0];

                    try
                    {
                        hh1 = tod5md[kh + 1].Split(',');
                        if (hh1[1] != "00/00/00 00:00:00")
                        {
                            attributetod1mdd2.Value = hh1[1];
                        }
                        else
                        {
                            attributetod1mdd2.Value = "00/00/00 00:00:00";
                        }
                    }
                    catch (Exception o)
                    {
                        attributetod1mdd2.Value = "00/00/00 00:00:00";
                    }
                    Temptod5md_h1.Attributes.Append(attributetod1mdd2);
                    attributeprmdtod121 = xml_doc.CreateAttribute("TOD");
                    attributeprmdtod121.Value = "5";
                    Temptod5md_h1.Attributes.Append(attributeprmdtod121);
                    attributetod1mdd21 = xml_doc.CreateAttribute("PARAMCODE");
                    attributetod1mdd21.Value = "P7-4-6-18-0";
                    Temptod5md_h1.Attributes.Append(attributetod1mdd21);
                    attributetod1mdd = xml_doc.CreateAttribute("UNIT");
                    attributetod1mdd.Value = "k";
                    Temptod5md_h1.Attributes.Append(attributetod1mdd);
                    attributetod1mdd1 = xml_doc.CreateAttribute("VALUE");
                    // attributetod1mdd1.Value = temptod1mdh1;
                    hh1 = new string[0];

                    try
                    {
                        hh1 = tod5md[kh + 1].Split(',');
                        if (hh1[0] != "")
                        {
                            attributetod1mdd1.Value = hh1[0];
                        }
                        else
                        {
                            attributetod1mdd1.Value = "0";
                        }
                    }
                    catch (Exception o)
                    {
                        attributetod1mdd1.Value = "0";
                    }
                    Temptod5md_h1.Attributes.Append(attributetod1mdd1);
                    h1rtc.AppendChild(Temptod5md_h1);
                    ///tod6h1//
                    attributetod1mdd2 = xml_doc.CreateAttribute("OCCDATE");
                    hh1 = new string[0];

                    try
                    {
                        hh1 = tod6md[kh + 1].Split(',');
                        if (hh1[1] != "00/00/00 00:00:00")
                        {
                            attributetod1mdd2.Value = hh1[1];
                        }
                        else
                        {
                            attributetod1mdd2.Value = "00/00/00 00:00:00";
                        }
                    }
                    catch (Exception o)
                    {
                        attributetod1mdd2.Value = "00/00/00 00:00:00";
                    }
                    Temptod6md_h1.Attributes.Append(attributetod1mdd2);
                    attributeprmdtod121 = xml_doc.CreateAttribute("TOD");
                    attributeprmdtod121.Value = "6";
                    Temptod6md_h1.Attributes.Append(attributeprmdtod121);
                    attributetod1mdd21 = xml_doc.CreateAttribute("PARAMCODE");
                    attributetod1mdd21.Value = "P7-4-6-18-0";
                    Temptod6md_h1.Attributes.Append(attributetod1mdd21);
                    attributetod1mdd = xml_doc.CreateAttribute("UNIT");
                    attributetod1mdd.Value = "k";
                    Temptod6md_h1.Attributes.Append(attributetod1mdd);
                    attributetod1mdd1 = xml_doc.CreateAttribute("VALUE");
                    // attributetod1mdd1.Value = temptod2mdh1;
                    hh1 = new string[0];

                    try
                    {
                        hh1 = tod6md[kh + 1].Split(',');
                        if (hh1[0] != "")
                        {
                            attributetod1mdd1.Value = hh1[0];
                        }
                        else
                        {
                            attributetod1mdd1.Value = "0";
                        }
                    }
                    catch(Exception o)
                    {
                        attributetod1mdd1.Value = "0";
                    }
                    Temptod6md_h1.Attributes.Append(attributetod1mdd1);
                    h1rtc.AppendChild(Temptod6md_h1);
                }

                ///d3-02///
                if (md.Length > 2 && md[2] != "")
                {
                    if (kwh.Length > 5)
                    {
                        attributert = xml_doc.CreateAttribute("DATETIME");
                        hh1 = new string[0];


                        hh1 = md[kh+1].Split(',');
                        if (hh1[1] != "00/00/00 00:00:00")
                        {
                            attributert.Value = hh1[1];
                        }
                        else
                        {
                            attributert.Value = "00/00/00 00:00:00";
                        }
                        //  attributert.Value = md[1].Substring(h, 8) + "00:00"; ;
                        h2rtc.Attributes.Append(attributert);
                        attribute1rt = xml_doc.CreateAttribute("MECHANSIM");
                        attribute1rt.Value = "AUTO";
                        h2rtc.Attributes.Append(attribute1rt);
                        //Meter31.AppendChild(prsntrtc);
                        Meter31.AppendChild(h2rtc);
                        attributert2 = xml_doc.CreateAttribute("DATETIME");
                        hh1 = new string[0];


                        hh1 = md[kh+2].Split(',');
                        if (hh1[1] != "00/00/00 00:00:00")
                        {
                            attributert2.Value = hh1[1];
                        }
                        else
                        {
                            attributert2.Value = "00/00/00 00:00:00";
                        }
                        // attributert2.Value = md[2].Substring(h, 8) + "00:00"; ;
                        h2rtc2.Attributes.Append(attributert2);
                        attribute1rt2 = xml_doc.CreateAttribute("MECHANSIM");
                        attribute1rt2.Value = "AUTO";
                        h2rtc2.Attributes.Append(attribute1rt2);
                        h2rtc.AppendChild(h2rtc2);

                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P7-1-5-0-0";
                        TempkWh_H2.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "k";
                        TempkWh_H2.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        //  attributeprkwh1.Value = tempkwhh2;
                        if (kwh[kh+2].Length > 0 && kwh[kh+2] != "")
                        {
                            attributeprkwh1.Value = kwh[kh+2];
                        }
                        else
                        {
                            attributeprkwh1.Value = "0.00";
                        }
                        TempkWh_H2.Attributes.Append(attributeprkwh1);
                        h2rtc.AppendChild(TempkWh_H2);
                        ///tod1kwh
                        attributeprkwhtod121 = xml_doc.CreateAttribute("TOD");
                        attributeprkwhtod121.Value = "1";
                        Temptod1kwh_h2.Attributes.Append(attributeprkwhtod121);
                        attributeprkwhtod12 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwhtod12.Value = "P7-1-18-0-0";
                        Temptod1kwh_h2.Attributes.Append(attributeprkwhtod12);
                        attributeprkwhtod1 = xml_doc.CreateAttribute("UNIT");
                        attributeprkwhtod1.Value = "k";
                        Temptod1kwh_h2.Attributes.Append(attributeprkwhtod1);
                        attributeprkwhtod11 = xml_doc.CreateAttribute("VALUE");
                        // attributeprkwhtod11.Value = temptod1kwhh2;
                        if (tod1kwh[kh+2].Length > 0 && tod1kwh[kh+2] != "")
                        {
                            attributeprkwhtod11.Value = tod1kwh[kh+2];
                        }
                        else
                        {
                            attributeprkwhtod11.Value = "0.00";
                        }
                        Temptod1kwh_h2.Attributes.Append(attributeprkwhtod11);
                        h2rtc.AppendChild(Temptod1kwh_h2);
                        ///tod2kwh
                        attributeprkwhtod121 = xml_doc.CreateAttribute("TOD");
                        attributeprkwhtod121.Value = "2";
                        Temptod2kwh_h2.Attributes.Append(attributeprkwhtod121);
                        attributeprkwhtod12 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwhtod12.Value = "P7-1-18-0-0";
                        Temptod2kwh_h2.Attributes.Append(attributeprkwhtod12);
                        attributeprkwhtod1 = xml_doc.CreateAttribute("UNIT");
                        attributeprkwhtod1.Value = "k";
                        Temptod2kwh_h2.Attributes.Append(attributeprkwhtod1);
                        attributeprkwhtod11 = xml_doc.CreateAttribute("VALUE");
                        //  attributeprkwhtod11.Value = temptod2kwhh2;
                        if (tod2kwh[kh+2].Length > 0 && tod2kwh[kh+2] != "")
                        {
                            attributeprkwhtod11.Value = tod2kwh[kh+2];
                        }
                        else
                        {
                            attributeprkwhtod11.Value = "0.00";
                        }
                        Temptod2kwh_h2.Attributes.Append(attributeprkwhtod11);
                        h2rtc.AppendChild(Temptod2kwh_h2);
                        ///tod3kwh//
                        attributeprkwhtod121 = xml_doc.CreateAttribute("TOD");
                        attributeprkwhtod121.Value = "3";
                        Temptod3kwh_h2.Attributes.Append(attributeprkwhtod121);
                        attributeprkwhtod12 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwhtod12.Value = "P7-1-18-0-0";
                        Temptod3kwh_h2.Attributes.Append(attributeprkwhtod12);
                        attributeprkwhtod1 = xml_doc.CreateAttribute("UNIT");
                        attributeprkwhtod1.Value = "k";
                        Temptod3kwh_h2.Attributes.Append(attributeprkwhtod1);
                        attributeprkwhtod11 = xml_doc.CreateAttribute("VALUE");
                        // attributeprkwhtod11.Value = temptod1kwhh2;
                        if (tod3kwh[kh+2].Length > 0 && tod3kwh[kh+2] != "")
                        {
                            attributeprkwhtod11.Value = tod3kwh[kh+2];
                        }
                        else
                        {
                            attributeprkwhtod11.Value = "0.00";
                        }
                        Temptod3kwh_h2.Attributes.Append(attributeprkwhtod11);
                        h2rtc.AppendChild(Temptod3kwh_h2);
                        ///tod4kwh
                        attributeprkwhtod121 = xml_doc.CreateAttribute("TOD");
                        attributeprkwhtod121.Value = "4";
                        Temptod4kwh_h2.Attributes.Append(attributeprkwhtod121);
                        attributeprkwhtod12 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwhtod12.Value = "P7-1-18-0-0";
                        Temptod4kwh_h2.Attributes.Append(attributeprkwhtod12);
                        attributeprkwhtod1 = xml_doc.CreateAttribute("UNIT");
                        attributeprkwhtod1.Value = "k";
                        Temptod4kwh_h2.Attributes.Append(attributeprkwhtod1);
                        attributeprkwhtod11 = xml_doc.CreateAttribute("VALUE");
                        //  attributeprkwhtod11.Value = temptod2kwhh2;
                        if (tod4kwh[kh+2].Length > 0 && tod4kwh[kh+2] != "")
                        {
                            attributeprkwhtod11.Value = tod4kwh[kh+2];
                        }
                        else
                        {
                            attributeprkwhtod11.Value = "0.00";
                        }
                        Temptod4kwh_h2.Attributes.Append(attributeprkwhtod11);
                        h2rtc.AppendChild(Temptod4kwh_h2);
                        ///tod5kwh//
                        attributeprkwhtod121 = xml_doc.CreateAttribute("TOD");
                        attributeprkwhtod121.Value = "5";
                        Temptod5kwh_h2.Attributes.Append(attributeprkwhtod121);
                        attributeprkwhtod12 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwhtod12.Value = "P7-1-18-0-0";
                        Temptod5kwh_h2.Attributes.Append(attributeprkwhtod12);
                        attributeprkwhtod1 = xml_doc.CreateAttribute("UNIT");
                        attributeprkwhtod1.Value = "k";
                        Temptod5kwh_h2.Attributes.Append(attributeprkwhtod1);
                        attributeprkwhtod11 = xml_doc.CreateAttribute("VALUE");
                        // attributeprkwhtod11.Value = temptod1kwhh2;
                        if (tod5kwh[kh+2].Length > 0 && tod5kwh[kh+2] != "")
                        {
                            attributeprkwhtod11.Value = tod5kwh[kh+2];
                        }
                        else
                        {
                            attributeprkwhtod11.Value = "0.00";
                        }
                        Temptod5kwh_h2.Attributes.Append(attributeprkwhtod11);
                        h2rtc.AppendChild(Temptod5kwh_h2);
                        ///tod6kwh
                        attributeprkwhtod121 = xml_doc.CreateAttribute("TOD");
                        attributeprkwhtod121.Value = "6";
                        Temptod6kwh_h2.Attributes.Append(attributeprkwhtod121);
                        attributeprkwhtod12 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwhtod12.Value = "P7-1-18-0-0";
                        Temptod6kwh_h2.Attributes.Append(attributeprkwhtod12);
                        attributeprkwhtod1 = xml_doc.CreateAttribute("UNIT");
                        attributeprkwhtod1.Value = "k";
                        Temptod6kwh_h2.Attributes.Append(attributeprkwhtod1);
                        attributeprkwhtod11 = xml_doc.CreateAttribute("VALUE");
                        //  attributeprkwhtod11.Value = temptod2kwhh2;
                        if (tod6kwh[kh+2].Length > 0 && tod6kwh[kh+2] != "")
                        {
                            attributeprkwhtod11.Value = tod6kwh[kh+2];
                        }
                        else
                        {
                            attributeprkwhtod11.Value = "0.00";
                        }
                        Temptod6kwh_h2.Attributes.Append(attributeprkwhtod11);
                        h2rtc.AppendChild(Temptod6kwh_h2);
                        ///h1md
                        attributeprmdd2 = xml_doc.CreateAttribute("OCCDATE");
                        hh1 = new string[0];


                        hh1 = md[kh+2].Split(',');
                        if (hh1[1] != "00/00/00 00:00:00")
                        {
                            attributeprmdd2.Value = hh1[1];
                        }
                        else
                        {
                            attributeprmdd2.Value = "00/00/00 00:00:00";
                        }
                        //   attributeprmdd2.Value = md[2].Substring(h, 17);
                        Tempmd_H2.Attributes.Append(attributeprmdd2);
                        attributeprmd2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprmd2.Value = "P7-4-6-18-0";
                        Tempmd_H2.Attributes.Append(attributeprmd2);
                        attributeprmd = xml_doc.CreateAttribute("UNIT");
                        attributeprmd.Value = "k";
                        Tempmd_H2.Attributes.Append(attributeprmd);
                        attributeprmd1 = xml_doc.CreateAttribute("VALUE");
                        //  attributeprmd1.Value = h2md;
                        hh1 = new string[0];


                        hh1 = md[kh+2].Split(',');
                        if (hh1[0] != "")
                        {
                            attributeprmd1.Value = hh1[0];
                        }
                        else
                        {
                            attributeprmd1.Value = "0";
                        }

                        Tempmd_H2.Attributes.Append(attributeprmd1);
                        h2rtc.AppendChild(Tempmd_H2);
                        //tod1md//
                        attributetod1mdd2 = xml_doc.CreateAttribute("OCCDATE");
                        hh1 = new string[0];


                        hh1 = tod1md[kh+2].Split(',');
                        if (hh1[1] != "00/00/00 00:00:00")
                        {
                            attributetod1mdd2.Value = hh1[1];
                        }
                        else
                        {
                            attributetod1mdd2.Value = "00/00/00 00:00:00";
                        }

                        Temptod1md_h2.Attributes.Append(attributetod1mdd2);
                        attributeprmdtod121 = xml_doc.CreateAttribute("TOD");
                        attributeprmdtod121.Value = "1";
                        Temptod1md_h2.Attributes.Append(attributeprmdtod121);
                        attributetod1mdd21 = xml_doc.CreateAttribute("PARAMCODE");
                        attributetod1mdd21.Value = "P7-4-6-18-0";
                        Temptod1md_h2.Attributes.Append(attributetod1mdd21);
                        attributetod1mdd = xml_doc.CreateAttribute("UNIT");
                        attributetod1mdd.Value = "k";
                        Temptod1md_h2.Attributes.Append(attributetod1mdd);
                        attributetod1mdd1 = xml_doc.CreateAttribute("VALUE");
                        hh1 = new string[0];


                        hh1 = tod1md[kh+2].Split(',');

                        if (hh1[0] != "")
                        {
                            attributetod1mdd1.Value = hh1[0];
                        }
                        else
                        {
                            attributetod1mdd1.Value = "0";
                        }

                        Temptod1md_h2.Attributes.Append(attributetod1mdd1);
                        h2rtc.AppendChild(Temptod1md_h2);
                        ///tod2h1//
                        attributetod1mdd2 = xml_doc.CreateAttribute("OCCDATE");
                        hh1 = new string[0];


                        hh1 = tod2md[kh+2].Split(',');
                        if (hh1[1] != "00/00/00 00:00:00")
                        {
                            attributetod1mdd2.Value = hh1[1];
                        }
                        else
                        {
                            attributetod1mdd2.Value = "00/00/00 00:00:00";
                        }

                        Temptod2md_h2.Attributes.Append(attributetod1mdd2);
                        attributeprmdtod121 = xml_doc.CreateAttribute("TOD");
                        attributeprmdtod121.Value = "2";
                        Temptod2md_h2.Attributes.Append(attributeprmdtod121);
                        attributetod1mdd21 = xml_doc.CreateAttribute("PARAMCODE");
                        attributetod1mdd21.Value = "P7-4-6-18-0";
                        Temptod2md_h2.Attributes.Append(attributetod1mdd21);
                        attributetod1mdd = xml_doc.CreateAttribute("UNIT");
                        attributetod1mdd.Value = "k";
                        Temptod2md_h2.Attributes.Append(attributetod1mdd);
                        attributetod1mdd1 = xml_doc.CreateAttribute("VALUE");
                        hh1 = new string[0];


                        hh1 = tod2md[kh+2].Split(',');
                        if (hh1[0] != "")
                        {
                            attributetod1mdd1.Value = hh1[0];
                        }
                        else
                        {
                            attributetod1mdd1.Value = "0";
                        }

                        Temptod2md_h2.Attributes.Append(attributetod1mdd1);
                        h2rtc.AppendChild(Temptod2md_h2);
                        ///tod3md//
                        attributetod1mdd2 = xml_doc.CreateAttribute("OCCDATE");
                        hh1 = new string[0];


                        hh1 = tod3md[kh+2].Split(',');
                        if (hh1[1] != "000/00/00 00:00:00")
                        {
                            attributetod1mdd2.Value = hh1[1];
                        }
                        else
                        {
                            attributetod1mdd2.Value = "00/00/00 00:00:00";
                        }

                        Temptod3md_h2.Attributes.Append(attributetod1mdd2);
                        attributeprmdtod121 = xml_doc.CreateAttribute("TOD");
                        attributeprmdtod121.Value = "3";
                        Temptod3md_h2.Attributes.Append(attributeprmdtod121);
                        attributetod1mdd21 = xml_doc.CreateAttribute("PARAMCODE");
                        attributetod1mdd21.Value = "P7-4-6-18-0";
                        Temptod3md_h2.Attributes.Append(attributetod1mdd21);
                        attributetod1mdd = xml_doc.CreateAttribute("UNIT");
                        attributetod1mdd.Value = "k";
                        Temptod3md_h2.Attributes.Append(attributetod1mdd);
                        attributetod1mdd1 = xml_doc.CreateAttribute("VALUE");
                        hh1 = new string[0];


                        hh1 = tod3md[kh+2].Split(',');
                        if (hh1[0] != "")
                        {
                            attributetod1mdd1.Value = hh1[0];
                        }
                        else
                        {
                            attributetod1mdd1.Value = "0";
                        }

                        Temptod3md_h2.Attributes.Append(attributetod1mdd1);
                        h2rtc.AppendChild(Temptod3md_h2);
                        ///tod4h1//
                        attributetod1mdd2 = xml_doc.CreateAttribute("OCCDATE");
                        hh1 = new string[0];


                        hh1 = tod4md[kh+2].Split(',');
                        if (hh1[1] != "00/00/00 00:00:00")
                        {
                            attributetod1mdd2.Value = hh1[1];
                        }
                        else
                        {
                            attributetod1mdd2.Value = "00/00/00 00:00:00";
                        }

                        Temptod4md_h2.Attributes.Append(attributetod1mdd2);
                        attributeprmdtod121 = xml_doc.CreateAttribute("TOD");
                        attributeprmdtod121.Value = "4";
                        Temptod4md_h2.Attributes.Append(attributeprmdtod121);
                        attributetod1mdd21 = xml_doc.CreateAttribute("PARAMCODE");
                        attributetod1mdd21.Value = "P7-4-6-18-0";
                        Temptod4md_h2.Attributes.Append(attributetod1mdd21);
                        attributetod1mdd = xml_doc.CreateAttribute("UNIT");
                        attributetod1mdd.Value = "k";
                        Temptod4md_h2.Attributes.Append(attributetod1mdd);
                        attributetod1mdd1 = xml_doc.CreateAttribute("VALUE");
                        hh1 = new string[0];


                        hh1 = tod4md[kh+2].Split(',');
                        if (hh1[0] != "")
                        {
                            attributetod1mdd1.Value = hh1[0];
                        }
                        else
                        {
                            attributetod1mdd1.Value = "0";
                        }

                        Temptod4md_h2.Attributes.Append(attributetod1mdd1);
                        h2rtc.AppendChild(Temptod4md_h2);
                        ///tod5md//
                        attributetod1mdd2 = xml_doc.CreateAttribute("OCCDATE");
                        hh1 = new string[0];


                        hh1 = tod5md[kh+2].Split(',');
                        if (hh1[1] != "00/00/00 00:00:00")
                        {
                            attributetod1mdd2.Value = hh1[1];
                        }
                        else
                        {
                            attributetod1mdd2.Value = "00/00/00 00:00:00";
                        }

                        Temptod5md_h2.Attributes.Append(attributetod1mdd2);
                        attributeprmdtod121 = xml_doc.CreateAttribute("TOD");
                        attributeprmdtod121.Value = "5";
                        Temptod5md_h2.Attributes.Append(attributeprmdtod121);
                        attributetod1mdd21 = xml_doc.CreateAttribute("PARAMCODE");
                        attributetod1mdd21.Value = "P7-4-6-18-0";
                        Temptod5md_h2.Attributes.Append(attributetod1mdd21);
                        attributetod1mdd = xml_doc.CreateAttribute("UNIT");
                        attributetod1mdd.Value = "k";
                        Temptod5md_h2.Attributes.Append(attributetod1mdd);
                        attributetod1mdd1 = xml_doc.CreateAttribute("VALUE");
                        hh1 = new string[0];


                        hh1 = tod5md[kh+2].Split(',');
                        if (hh1[0] != "")
                        {
                            attributetod1mdd1.Value = hh1[0];
                        }
                        else
                        {
                            attributetod1mdd1.Value = "0";
                        }

                        Temptod5md_h2.Attributes.Append(attributetod1mdd1);
                        h2rtc.AppendChild(Temptod5md_h2);
                        ///tod6h1//
                        attributetod1mdd2 = xml_doc.CreateAttribute("OCCDATE");
                        hh1 = new string[0];


                        hh1 = tod6md[kh+2].Split(',');
                        if (hh1[1] != "00/00/00 00:00:00")
                        {
                            attributetod1mdd2.Value = hh1[1];
                        }
                        else
                        {
                            attributetod1mdd2.Value = "00/00/00 00:00:00";
                        }

                        Temptod6md_h2.Attributes.Append(attributetod1mdd2);
                        attributeprmdtod121 = xml_doc.CreateAttribute("TOD");
                        attributeprmdtod121.Value = "6";
                        Temptod6md_h2.Attributes.Append(attributeprmdtod121);
                        attributetod1mdd21 = xml_doc.CreateAttribute("PARAMCODE");
                        attributetod1mdd21.Value = "P7-4-6-18-0";
                        Temptod6md_h2.Attributes.Append(attributetod1mdd21);
                        attributetod1mdd = xml_doc.CreateAttribute("UNIT");
                        attributetod1mdd.Value = "k";
                        Temptod6md_h2.Attributes.Append(attributetod1mdd);
                        attributetod1mdd1 = xml_doc.CreateAttribute("VALUE");
                        hh1 = new string[0];


                        hh1 = tod6md[kh+2].Split(',');
                        if (hh1[0] != "")
                        {
                            attributetod1mdd1.Value = hh1[0];
                        }
                        else
                        {
                            attributetod1mdd1.Value = "0";
                        }

                        Temptod6md_h2.Attributes.Append(attributetod1mdd1);
                        h2rtc.AppendChild(Temptod6md_h2);
                    }

                    ///d3-03//
                    if (md[kh+3].Length > 3 && md[kh+3] != "")
                     //   if (md[kh + 3] != "")
                    {

                        attributert = xml_doc.CreateAttribute("DATETIME");
                        hh1 = new string[0];


                        hh1 = md[kh+2].Split(',');
                        if (hh1[1] != "00/00/00 00:00:00")
                        {
                            attributert.Value = hh1[1];
                        }
                        else
                        {
                            attributert.Value = "00/00/00 00:00:00";
                        }
                        // attributert.Value = md[2].Substring(h, 8) + "00:00"; ;
                        h3rtc.Attributes.Append(attributert);
                        attribute1rt = xml_doc.CreateAttribute("MECHANSIM");
                        attribute1rt.Value = "AUTO";
                        h3rtc.Attributes.Append(attribute1rt);
                        //Meter31.AppendChild(prsntrtc);
                        Meter31.AppendChild(h3rtc);
                        attributert2 = xml_doc.CreateAttribute("DATETIME");
                        hh1 = new string[0];


                        hh1 = md[kh+3].Split(',');
                        if (hh1[1] != "00/00/00 00:00:00")
                        {
                            attributert2.Value = hh1[1];
                        }
                        else
                        {
                            attributert2.Value = "00/00/00 00:00:00";
                        }
                        // attributert2.Value = md[3].Substring(h, 8) + "00:00"; ;
                        h3rtc2.Attributes.Append(attributert2);
                        attribute1rt2 = xml_doc.CreateAttribute("MECHANSIM");
                        attribute1rt2.Value = "AUTO";
                        h3rtc2.Attributes.Append(attribute1rt2);
                        h3rtc.AppendChild(h3rtc2);

                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P7-1-5-0-0";
                        TempkWh_H3.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "k";
                        TempkWh_H3.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        if (kwh[kh+3].Length > 0 && kwh[kh+3] != "")
                        {
                            attributeprkwh1.Value = kwh[kh+3];
                        }
                        else
                        {
                            attributeprkwh1.Value = "0.00";
                        }
                        TempkWh_H3.Attributes.Append(attributeprkwh1);
                        h3rtc.AppendChild(TempkWh_H3);
                        ///tod1kwh
                        attributeprkwhtod121 = xml_doc.CreateAttribute("TOD");
                        attributeprkwhtod121.Value = "1";
                        Temptod1kwh_h3.Attributes.Append(attributeprkwhtod121);
                        attributeprkwhtod12 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwhtod12.Value = "P7-1-18-0-0";
                        Temptod1kwh_h3.Attributes.Append(attributeprkwhtod12);
                        attributeprkwhtod1 = xml_doc.CreateAttribute("UNIT");
                        attributeprkwhtod1.Value = "k";
                        Temptod1kwh_h3.Attributes.Append(attributeprkwhtod1);
                        attributeprkwhtod11 = xml_doc.CreateAttribute("VALUE");
                        if (tod1kwh[kh+3].Length > 0 && tod1kwh[kh+3] != "")
                        {
                            attributeprkwhtod11.Value = tod1kwh[kh+3];
                        }
                        else
                        {
                            attributeprkwhtod11.Value = "0.00";
                        }
                        Temptod1kwh_h3.Attributes.Append(attributeprkwhtod11);
                        h3rtc.AppendChild(Temptod1kwh_h3);
                        ///tod2kwh
                        attributeprkwhtod121 = xml_doc.CreateAttribute("TOD");
                        attributeprkwhtod121.Value = "2";
                        Temptod2kwh_h3.Attributes.Append(attributeprkwhtod121);
                        attributeprkwhtod12 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwhtod12.Value = "P7-1-18-0-0";
                        Temptod2kwh_h3.Attributes.Append(attributeprkwhtod12);
                        attributeprkwhtod1 = xml_doc.CreateAttribute("UNIT");
                        attributeprkwhtod1.Value = "k";
                        Temptod2kwh_h3.Attributes.Append(attributeprkwhtod1);
                        attributeprkwhtod11 = xml_doc.CreateAttribute("VALUE");
                        if (tod2kwh[kh+3].Length > 0 && tod2kwh[kh+3] != "")
                        {
                            attributeprkwhtod11.Value = tod2kwh[kh+3];
                        }
                        else
                        {
                            attributeprkwhtod11.Value = "0.00";
                        }
                        Temptod2kwh_h3.Attributes.Append(attributeprkwhtod11);
                        h3rtc.AppendChild(Temptod2kwh_h3);
                        ///tod3kwh//
                        attributeprkwhtod121 = xml_doc.CreateAttribute("TOD");
                        attributeprkwhtod121.Value = "3";
                        Temptod3kwh_h3.Attributes.Append(attributeprkwhtod121);
                        attributeprkwhtod12 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwhtod12.Value = "P7-1-18-0-0";
                        Temptod3kwh_h3.Attributes.Append(attributeprkwhtod12);
                        attributeprkwhtod1 = xml_doc.CreateAttribute("UNIT");
                        attributeprkwhtod1.Value = "k";
                        Temptod3kwh_h3.Attributes.Append(attributeprkwhtod1);
                        attributeprkwhtod11 = xml_doc.CreateAttribute("VALUE");
                        if (tod3kwh[kh+3].Length > 0 && tod3kwh[kh+3] != "")
                        {
                            attributeprkwhtod11.Value = tod3kwh[kh+3];
                        }
                        else
                        {
                            attributeprkwhtod11.Value = "0.00";
                        }
                        Temptod3kwh_h3.Attributes.Append(attributeprkwhtod11);
                        h3rtc.AppendChild(Temptod3kwh_h3);
                        ///tod4kwh
                        attributeprkwhtod121 = xml_doc.CreateAttribute("TOD");
                        attributeprkwhtod121.Value = "4";
                        Temptod4kwh_h3.Attributes.Append(attributeprkwhtod121);
                        attributeprkwhtod12 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwhtod12.Value = "P7-1-18-0-0";
                        Temptod4kwh_h3.Attributes.Append(attributeprkwhtod12);
                        attributeprkwhtod1 = xml_doc.CreateAttribute("UNIT");
                        attributeprkwhtod1.Value = "k";
                        Temptod4kwh_h3.Attributes.Append(attributeprkwhtod1);
                        attributeprkwhtod11 = xml_doc.CreateAttribute("VALUE");
                        if (tod4kwh[kh+3].Length > 0 && tod4kwh[kh+3] != "")
                        {
                            attributeprkwhtod11.Value = tod4kwh[kh+3];
                        }
                        else
                        {
                            attributeprkwhtod11.Value = "0.00";
                        }
                        Temptod4kwh_h3.Attributes.Append(attributeprkwhtod11);
                        h3rtc.AppendChild(Temptod4kwh_h3);
                        ///tod5kwh//
                        attributeprkwhtod121 = xml_doc.CreateAttribute("TOD");
                        attributeprkwhtod121.Value = "5";
                        Temptod5kwh_h3.Attributes.Append(attributeprkwhtod121);
                        attributeprkwhtod12 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwhtod12.Value = "P7-1-18-0-0";
                        Temptod5kwh_h3.Attributes.Append(attributeprkwhtod12);
                        attributeprkwhtod1 = xml_doc.CreateAttribute("UNIT");
                        attributeprkwhtod1.Value = "k";
                        Temptod5kwh_h3.Attributes.Append(attributeprkwhtod1);
                        attributeprkwhtod11 = xml_doc.CreateAttribute("VALUE");
                        if (tod5kwh[kh+3].Length > 0 && tod5kwh[kh+3] != "")
                        {
                            attributeprkwhtod11.Value = tod5kwh[kh+3];
                        }
                        else
                        {
                            attributeprkwhtod11.Value = "0.00";
                        }
                        Temptod5kwh_h3.Attributes.Append(attributeprkwhtod11);
                        h3rtc.AppendChild(Temptod5kwh_h3);
                        ///tod6kwh
                        attributeprkwhtod121 = xml_doc.CreateAttribute("TOD");
                        attributeprkwhtod121.Value = "6";
                        Temptod6kwh_h3.Attributes.Append(attributeprkwhtod121);
                        attributeprkwhtod12 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwhtod12.Value = "P7-1-18-0-0";
                        Temptod6kwh_h3.Attributes.Append(attributeprkwhtod12);
                        attributeprkwhtod1 = xml_doc.CreateAttribute("UNIT");
                        attributeprkwhtod1.Value = "k";
                        Temptod6kwh_h3.Attributes.Append(attributeprkwhtod1);
                        attributeprkwhtod11 = xml_doc.CreateAttribute("VALUE");
                        if (tod6kwh[kh+3].Length > 0 && tod6kwh[kh+3] != "")
                        {
                            attributeprkwhtod11.Value = tod6kwh[kh+3];
                        }
                        else
                        {
                            attributeprkwhtod11.Value = "0.00";
                        }
                        Temptod6kwh_h3.Attributes.Append(attributeprkwhtod11);
                        h3rtc.AppendChild(Temptod6kwh_h3);
                        ///h1md
                        attributeprmdd2 = xml_doc.CreateAttribute("OCCDATE");
                        hh1 = new string[0];


                        hh1 = md[kh+3].Split(',');
                        if (hh1[1] != "00/00/00 00:00:00")
                        {
                            attributeprmdd2.Value = hh1[1];
                        }
                        else
                        {
                            attributeprmdd2.Value = "00/00/00 00:00:00";
                        }

                        Tempmd_H3.Attributes.Append(attributeprmdd2);
                        attributeprmd2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprmd2.Value = "P7-4-6-18-0";
                        Tempmd_H3.Attributes.Append(attributeprmd2);
                        attributeprmd = xml_doc.CreateAttribute("UNIT");
                        attributeprmd.Value = "k";
                        Tempmd_H3.Attributes.Append(attributeprmd);
                        attributeprmd1 = xml_doc.CreateAttribute("VALUE");
                        hh1 = new string[0];


                        hh1 = md[kh+3].Split(',');
                        if (hh1[0] != "")
                        {
                            attributeprmd1.Value = hh1[0];
                        }
                        else
                        {
                            attributeprmd1.Value = "0";
                        }

                        Tempmd_H3.Attributes.Append(attributeprmd1);
                        h3rtc.AppendChild(Tempmd_H3);
                        //tod1md//
                        attributetod1mdd2 = xml_doc.CreateAttribute("OCCDATE");
                        hh1 = new string[0];


                        hh1 = tod1md[kh+3].Split(',');
                        if (hh1[1] != "00/00/00 00:00:00")
                        {
                            attributetod1mdd2.Value = hh1[1];
                        }
                        else
                        {
                            attributetod1mdd2.Value = "00/00/00 00:00:00";
                        }

                        Temptod1md_h3.Attributes.Append(attributetod1mdd2);
                        attributeprmdtod121 = xml_doc.CreateAttribute("TOD");
                        attributeprmdtod121.Value = "1";
                        Temptod1md_h3.Attributes.Append(attributeprmdtod121);
                        attributetod1mdd21 = xml_doc.CreateAttribute("PARAMCODE");
                        attributetod1mdd21.Value = "P7-4-6-18-0";
                        Temptod1md_h3.Attributes.Append(attributetod1mdd21);
                        attributetod1mdd = xml_doc.CreateAttribute("UNIT");
                        attributetod1mdd.Value = "k";
                        Temptod1md_h3.Attributes.Append(attributetod1mdd);
                        attributetod1mdd1 = xml_doc.CreateAttribute("VALUE");
                        hh1 = new string[0];


                        hh1 = tod1md[kh+3].Split(',');
                        if (hh1[0] != "")
                        {
                            attributetod1mdd1.Value = hh1[0];
                        }
                        else
                        {
                            attributetod1mdd1.Value = "0";
                        }

                        Temptod1md_h3.Attributes.Append(attributetod1mdd1);
                        h3rtc.AppendChild(Temptod1md_h3);
                        ///tod2h1//
                        attributetod1mdd2 = xml_doc.CreateAttribute("OCCDATE");
                        hh1 = new string[0];


                        hh1 = tod2md[kh+3].Split(',');
                        if (hh1[1] != "00/00/00 00:00:00")
                        {
                            attributetod1mdd2.Value = hh1[1];
                        }
                        else
                        {
                            attributetod1mdd2.Value = "00/00/00 00:00:00";
                        }

                        Temptod2md_h3.Attributes.Append(attributetod1mdd2);
                        attributeprmdtod121 = xml_doc.CreateAttribute("TOD");
                        attributeprmdtod121.Value = "2";
                        Temptod2md_h3.Attributes.Append(attributeprmdtod121);
                        attributetod1mdd21 = xml_doc.CreateAttribute("PARAMCODE");
                        attributetod1mdd21.Value = "P7-4-6-18-0";
                        Temptod2md_h3.Attributes.Append(attributetod1mdd21);
                        attributetod1mdd = xml_doc.CreateAttribute("UNIT");
                        attributetod1mdd.Value = "k";
                        Temptod2md_h3.Attributes.Append(attributetod1mdd);
                        attributetod1mdd1 = xml_doc.CreateAttribute("VALUE");
                        hh1 = new string[0];


                        hh1 = tod2md[kh+3].Split(',');
                        if (hh1[0] != "")
                        {
                            attributetod1mdd1.Value = hh1[0];
                        }
                        else
                        {
                            attributetod1mdd1.Value = "0";
                        }

                        Temptod2md_h3.Attributes.Append(attributetod1mdd1);
                        h3rtc.AppendChild(Temptod2md_h3);
                        ///tod3md//
                        attributetod1mdd2 = xml_doc.CreateAttribute("OCCDATE");
                        hh1 = new string[0];


                        hh1 = tod3md[kh+3].Split(',');
                        if (hh1[1] != "00/00/00 00:00:00")
                        {
                            attributetod1mdd2.Value = hh1[1];
                        }
                        else
                        {
                            attributetod1mdd2.Value = "00/00/00 00:00:00";
                        }

                        Temptod3md_h3.Attributes.Append(attributetod1mdd2);
                        attributeprmdtod121 = xml_doc.CreateAttribute("TOD");
                        attributeprmdtod121.Value = "3";
                        Temptod3md_h3.Attributes.Append(attributeprmdtod121);
                        attributetod1mdd21 = xml_doc.CreateAttribute("PARAMCODE");
                        attributetod1mdd21.Value = "P7-4-6-18-0";
                        Temptod3md_h3.Attributes.Append(attributetod1mdd21);
                        attributetod1mdd = xml_doc.CreateAttribute("UNIT");
                        attributetod1mdd.Value = "k";
                        Temptod3md_h3.Attributes.Append(attributetod1mdd);
                        attributetod1mdd1 = xml_doc.CreateAttribute("VALUE");
                        hh1 = new string[0];


                        hh1 = tod3md[kh+3].Split(',');
                        if (hh1[0] != "")
                        {
                            attributetod1mdd1.Value = hh1[0];
                        }
                        else
                        {
                            attributetod1mdd1.Value = "0";
                        }

                        Temptod3md_h3.Attributes.Append(attributetod1mdd1);
                        h3rtc.AppendChild(Temptod3md_h3);
                        ///tod4h1//
                        attributetod1mdd2 = xml_doc.CreateAttribute("OCCDATE");
                        hh1 = new string[0];


                        hh1 = tod4md[kh+3].Split(',');
                        if (hh1[1] != "00/00/00 00:00:00")
                        {
                            attributetod1mdd2.Value = hh1[1];
                        }
                        else
                        {
                            attributetod1mdd2.Value = "00/00/00 00:00:00";
                        }

                        Temptod4md_h3.Attributes.Append(attributetod1mdd2);
                        attributeprmdtod121 = xml_doc.CreateAttribute("TOD");
                        attributeprmdtod121.Value = "4";
                        Temptod4md_h3.Attributes.Append(attributeprmdtod121);
                        attributetod1mdd21 = xml_doc.CreateAttribute("PARAMCODE");
                        attributetod1mdd21.Value = "P7-4-6-18-0";
                        Temptod4md_h3.Attributes.Append(attributetod1mdd21);
                        attributetod1mdd = xml_doc.CreateAttribute("UNIT");
                        attributetod1mdd.Value = "k";
                        Temptod4md_h3.Attributes.Append(attributetod1mdd);
                        attributetod1mdd1 = xml_doc.CreateAttribute("VALUE");
                        hh1 = new string[0];


                        hh1 = tod4md[kh+3].Split(',');
                        if (hh1[0] != "")
                        {
                            attributetod1mdd1.Value = hh1[0];
                        }
                        else
                        {
                            attributetod1mdd1.Value = "0";
                        }

                        Temptod4md_h3.Attributes.Append(attributetod1mdd1);
                        h3rtc.AppendChild(Temptod4md_h3);
                        ///tod5md//
                        attributetod1mdd2 = xml_doc.CreateAttribute("OCCDATE");
                        hh1 = new string[0];


                        hh1 = tod5md[kh+3].Split(',');
                        if (hh1[1] != "00/00/00 00:00:00")
                        {
                            attributetod1mdd2.Value = hh1[1];
                        }
                        else
                        {
                            attributetod1mdd2.Value = "00/00/00 00:00:00";
                        }

                        Temptod5md_h3.Attributes.Append(attributetod1mdd2);
                        attributeprmdtod121 = xml_doc.CreateAttribute("TOD");
                        attributeprmdtod121.Value = "5";
                        Temptod5md_h3.Attributes.Append(attributeprmdtod121);
                        attributetod1mdd21 = xml_doc.CreateAttribute("PARAMCODE");
                        attributetod1mdd21.Value = "P7-4-6-18-0";
                        Temptod5md_h3.Attributes.Append(attributetod1mdd21);
                        attributetod1mdd = xml_doc.CreateAttribute("UNIT");
                        attributetod1mdd.Value = "k";
                        Temptod5md_h3.Attributes.Append(attributetod1mdd);
                        attributetod1mdd1 = xml_doc.CreateAttribute("VALUE");
                        hh1 = new string[0];


                        hh1 = tod5md[kh+3].Split(',');
                        if (hh1[0] != "")
                        {
                            attributetod1mdd1.Value = hh1[0];
                        }
                        else
                        {
                            attributetod1mdd1.Value = "0";
                        }

                        Temptod5md_h3.Attributes.Append(attributetod1mdd1);
                        h3rtc.AppendChild(Temptod5md_h3);
                        ///tod6h1//
                        attributetod1mdd2 = xml_doc.CreateAttribute("OCCDATE");
                        hh1 = new string[0];


                        hh1 = tod6md[kh+3].Split(',');
                        if (hh1[1] != "00/00/00 00:00:00")
                        {
                            attributetod1mdd2.Value = hh1[1];
                        }
                        else
                        {
                            attributetod1mdd2.Value = "00/00/00 00:00:00";
                        }

                        Temptod6md_h3.Attributes.Append(attributetod1mdd2);
                        attributeprmdtod121 = xml_doc.CreateAttribute("TOD");
                        attributeprmdtod121.Value = "6";
                        Temptod6md_h3.Attributes.Append(attributeprmdtod121);
                        attributetod1mdd21 = xml_doc.CreateAttribute("PARAMCODE");
                        attributetod1mdd21.Value = "P7-4-6-18-0";
                        Temptod6md_h3.Attributes.Append(attributetod1mdd21);
                        attributetod1mdd = xml_doc.CreateAttribute("UNIT");
                        attributetod1mdd.Value = "k";
                        Temptod6md_h3.Attributes.Append(attributetod1mdd);
                        attributetod1mdd1 = xml_doc.CreateAttribute("VALUE");
                        hh1 = new string[0];


                        hh1 = tod6md[kh+3].Split(',');
                        if (hh1[0] != "")
                        {
                            attributetod1mdd1.Value = hh1[0];
                        }
                        else
                        {
                            attributetod1mdd1.Value = "0";
                        }

                        Temptod6md_h3.Attributes.Append(attributetod1mdd1);
                        h3rtc.AppendChild(Temptod6md_h3);
                    }
                    //d3-04//
                  //  if (md[kh+4].Length > 4 && md[kh+4] != "")
                        if ( md[kh + 4] != "")
                    {
                        attributert = xml_doc.CreateAttribute("DATETIME");
                        hh1 = new string[0];


                        hh1 = md[kh+3].Split(',');
                        if (hh1[1] != "00/00/00 00:00:00")
                        {
                            attributert.Value = hh1[1];
                        }
                        else
                        {
                            attributert.Value = "00/00/00 00:00:00";
                        }
                        // attributert.Value = md[3].Substring(h, 8) + "00:00"; ;
                        h4rtc.Attributes.Append(attributert);
                        attribute1rt = xml_doc.CreateAttribute("MECHANSIM");
                        attribute1rt.Value = "AUTO";
                        h4rtc.Attributes.Append(attribute1rt);

                        //Meter31.AppendChild(prsntrtc);
                        Meter31.AppendChild(h4rtc);
                        attributert2 = xml_doc.CreateAttribute("DATETIME");
                        hh1 = new string[0];


                        hh1 = md[kh+4].Split(',');
                        if (hh1[1] != "00/00/00 00:00:00")
                        {
                            attributert2.Value = hh1[1];
                        }
                        else
                        {
                            attributert2.Value = "00/00/00 00:00:00";
                        }
                        //  attributert2.Value = md[4].Substring(h, 8) + "00:00"; ;
                        h4rtc2.Attributes.Append(attributert2);
                        attribute1rt2 = xml_doc.CreateAttribute("MECHANSIM");
                        attribute1rt2.Value = "AUTO";
                        h4rtc2.Attributes.Append(attribute1rt2);
                        h4rtc.AppendChild(h4rtc2);

                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P7-1-5-0-0";
                        TempkWh_H4.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "k";
                        TempkWh_H4.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        if (kwh[kh+4].Length > 0 && kwh[kh+4] != "")
                        {
                            attributeprkwh1.Value = kwh[4];
                        }
                        else
                        {
                            attributeprkwh1.Value = "0.00";
                        }
                        TempkWh_H4.Attributes.Append(attributeprkwh1);
                        h4rtc.AppendChild(TempkWh_H4);
                        ///tod1kwh
                        attributeprkwhtod121 = xml_doc.CreateAttribute("TOD");
                        attributeprkwhtod121.Value = "1";
                        Temptod1kwh_h4.Attributes.Append(attributeprkwhtod121);
                        attributeprkwhtod12 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwhtod12.Value = "P7-1-18-0-0";
                        Temptod1kwh_h4.Attributes.Append(attributeprkwhtod12);
                        attributeprkwhtod1 = xml_doc.CreateAttribute("UNIT");
                        attributeprkwhtod1.Value = "k";
                        Temptod1kwh_h4.Attributes.Append(attributeprkwhtod1);
                        attributeprkwhtod11 = xml_doc.CreateAttribute("VALUE");
                        if (tod1kwh[kh+4].Length > 0 && tod1kwh[kh+4] != "")
                        {
                            attributeprkwhtod11.Value = tod1kwh[kh+4];
                        }
                        else
                        {
                            attributeprkwhtod11.Value = "0.00";
                        }
                        Temptod1kwh_h4.Attributes.Append(attributeprkwhtod11);
                        h4rtc.AppendChild(Temptod1kwh_h4);
                        ///tod2kwh
                        attributeprkwhtod121 = xml_doc.CreateAttribute("TOD");
                        attributeprkwhtod121.Value = "2";
                        Temptod2kwh_h4.Attributes.Append(attributeprkwhtod121);
                        attributeprkwhtod12 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwhtod12.Value = "P7-1-18-0-0";
                        Temptod2kwh_h4.Attributes.Append(attributeprkwhtod12);
                        attributeprkwhtod1 = xml_doc.CreateAttribute("UNIT");
                        attributeprkwhtod1.Value = "k";
                        Temptod2kwh_h4.Attributes.Append(attributeprkwhtod1);
                        attributeprkwhtod11 = xml_doc.CreateAttribute("VALUE");
                        if (tod2kwh[kh+4].Length > 0 && tod2kwh[kh+4] != "")
                        {
                            attributeprkwhtod11.Value = tod2kwh[kh+4];
                        }
                        else
                        {
                            attributeprkwhtod11.Value = "0.00";
                        }
                        Temptod2kwh_h4.Attributes.Append(attributeprkwhtod11);
                        h4rtc.AppendChild(Temptod2kwh_h4);
                        ///tod3kwh//
                        attributeprkwhtod121 = xml_doc.CreateAttribute("TOD");
                        attributeprkwhtod121.Value = "3";
                        Temptod3kwh_h4.Attributes.Append(attributeprkwhtod121);
                        attributeprkwhtod12 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwhtod12.Value = "P7-1-18-0-0";
                        Temptod3kwh_h4.Attributes.Append(attributeprkwhtod12);
                        attributeprkwhtod1 = xml_doc.CreateAttribute("UNIT");
                        attributeprkwhtod1.Value = "k";
                        Temptod3kwh_h4.Attributes.Append(attributeprkwhtod1);
                        attributeprkwhtod11 = xml_doc.CreateAttribute("VALUE");
                        if (tod3kwh[kh+4].Length > 0 && tod3kwh[kh+4] != "")
                        {
                            attributeprkwhtod11.Value = tod3kwh[kh+4];
                        }
                        else
                        {
                            attributeprkwhtod11.Value = "0.00";
                        }
                        Temptod3kwh_h4.Attributes.Append(attributeprkwhtod11);
                        h4rtc.AppendChild(Temptod3kwh_h4);
                        ///tod4kwh
                        attributeprkwhtod121 = xml_doc.CreateAttribute("TOD");
                        attributeprkwhtod121.Value = "2";
                        Temptod4kwh_h4.Attributes.Append(attributeprkwhtod121);
                        attributeprkwhtod12 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwhtod12.Value = "P7-1-18-0-0";
                        Temptod4kwh_h4.Attributes.Append(attributeprkwhtod12);
                        attributeprkwhtod1 = xml_doc.CreateAttribute("UNIT");
                        attributeprkwhtod1.Value = "k";
                        Temptod4kwh_h4.Attributes.Append(attributeprkwhtod1);
                        attributeprkwhtod11 = xml_doc.CreateAttribute("VALUE");
                        if (tod4kwh[kh+4].Length > 0 && tod4kwh[kh+4] != "")
                        {
                            attributeprkwhtod11.Value = tod4kwh[kh+4];
                        }
                        else
                        {
                            attributeprkwhtod11.Value = "0.00";
                        }
                        Temptod4kwh_h4.Attributes.Append(attributeprkwhtod11);
                        h4rtc.AppendChild(Temptod4kwh_h4);
                        //tod5kwh//
                        attributeprkwhtod121 = xml_doc.CreateAttribute("TOD");
                        attributeprkwhtod121.Value = "5";
                        Temptod5kwh_h4.Attributes.Append(attributeprkwhtod121);
                        attributeprkwhtod12 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwhtod12.Value = "P7-1-18-0-0";
                        Temptod5kwh_h4.Attributes.Append(attributeprkwhtod12);
                        attributeprkwhtod1 = xml_doc.CreateAttribute("UNIT");
                        attributeprkwhtod1.Value = "k";
                        Temptod5kwh_h4.Attributes.Append(attributeprkwhtod1);
                        attributeprkwhtod11 = xml_doc.CreateAttribute("VALUE");
                        if (tod5kwh[kh+4].Length > 0 && tod5kwh[kh+4] != "")
                        {
                            attributeprkwhtod11.Value = tod5kwh[kh+4];
                        }
                        else
                        {
                            attributeprkwhtod11.Value = "0.00";
                        }
                        Temptod5kwh_h4.Attributes.Append(attributeprkwhtod11);
                        h4rtc.AppendChild(Temptod5kwh_h4);
                        ///tod6kwh
                        attributeprkwhtod121 = xml_doc.CreateAttribute("TOD");
                        attributeprkwhtod121.Value = "6";
                        Temptod6kwh_h4.Attributes.Append(attributeprkwhtod121);
                        attributeprkwhtod12 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwhtod12.Value = "P7-1-18-0-0";
                        Temptod6kwh_h4.Attributes.Append(attributeprkwhtod12);
                        attributeprkwhtod1 = xml_doc.CreateAttribute("UNIT");
                        attributeprkwhtod1.Value = "k";
                        Temptod6kwh_h4.Attributes.Append(attributeprkwhtod1);
                        attributeprkwhtod11 = xml_doc.CreateAttribute("VALUE");
                        if (tod6kwh[kh+4].Length > 0 && tod6kwh[kh+4] != "")
                        {
                            attributeprkwhtod11.Value = tod6kwh[kh+4];
                        }
                        else
                        {
                            attributeprkwhtod11.Value = "0.00";
                        }
                        Temptod6kwh_h4.Attributes.Append(attributeprkwhtod11);
                        h4rtc.AppendChild(Temptod6kwh_h4);
                        ///h1md
                        attributeprmdd2 = xml_doc.CreateAttribute("OCCDATE");
                        hh1 = new string[0];


                        hh1 = md[kh+4].Split(',');
                        if (hh1[0] != "")
                        {
                            attributeprmdd2.Value = hh1[0];
                        }
                        else
                        {
                            attributeprmdd2.Value = "0";
                        }

                        Tempmd_H4.Attributes.Append(attributeprmdd2);
                        attributeprmd2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprmd2.Value = "P7-4-6-18-0";
                        Tempmd_H4.Attributes.Append(attributeprmd2);
                        attributeprmd = xml_doc.CreateAttribute("UNIT");
                        attributeprmd.Value = "k";
                        Tempmd_H4.Attributes.Append(attributeprmd);
                        attributeprmd1 = xml_doc.CreateAttribute("VALUE");
                        hh1 = new string[0];


                        hh1 = md[kh+4].Split(',');
                        if (hh1[1] != "00/00/00 00:00:00")
                        {
                            attributeprmd1.Value = hh1[1];
                        }
                        else
                        {
                            attributeprmd1.Value = "00/00/00 00:00:00";
                        }

                        Tempmd_H4.Attributes.Append(attributeprmd1);
                        h4rtc.AppendChild(Tempmd_H4);
                        //tod1md//
                        attributetod1mdd2 = xml_doc.CreateAttribute("OCCDATE");
                        hh1 = new string[0];


                        hh1 = tod1md[kh+4].Split(',');
                        if (hh1[1] != "00/00/00 00:00:00")
                        {
                            attributetod1mdd2.Value = hh1[1];
                        }
                        else
                        {
                            attributetod1mdd2.Value = "00/00/00 00:00:00";
                        }

                        Temptod1md_h4.Attributes.Append(attributetod1mdd2);
                        attributeprmdtod121 = xml_doc.CreateAttribute("TOD");
                        attributeprmdtod121.Value = "1";
                        Temptod1md_h4.Attributes.Append(attributeprmdtod121);
                        attributetod1mdd21 = xml_doc.CreateAttribute("PARAMCODE");
                        attributetod1mdd21.Value = "P7-4-6-18-0";
                        Temptod1md_h4.Attributes.Append(attributetod1mdd21);
                        attributetod1mdd = xml_doc.CreateAttribute("UNIT");
                        attributetod1mdd.Value = "k";
                        Temptod1md_h4.Attributes.Append(attributetod1mdd);
                        attributetod1mdd1 = xml_doc.CreateAttribute("VALUE");
                        hh1 = new string[0];


                        hh1 = tod1md[kh+4].Split(',');
                        if (hh1[0] != "")
                        {
                            attributetod1mdd1.Value = hh1[0];
                        }
                        else
                        {
                            attributetod1mdd1.Value = "0";
                        }

                        Temptod1md_h4.Attributes.Append(attributetod1mdd1);
                        h4rtc.AppendChild(Temptod1md_h4);
                        ///tod2h1//
                        attributetod1mdd2 = xml_doc.CreateAttribute("OCCDATE");
                        hh1 = new string[0];


                        hh1 = tod2md[kh+4].Split(',');
                        if (hh1[1] != "00/00/00 00:00:00")
                        {
                            attributetod1mdd2.Value = hh1[1];
                        }
                        else
                        {
                            attributetod1mdd2.Value = "00/00/00 00:00:00";
                        }

                        Temptod2md_h4.Attributes.Append(attributetod1mdd2);
                        attributeprmdtod121 = xml_doc.CreateAttribute("TOD");
                        attributeprmdtod121.Value = "2";
                        Temptod2md_h4.Attributes.Append(attributeprmdtod121);
                        attributetod1mdd21 = xml_doc.CreateAttribute("PARAMCODE");
                        attributetod1mdd21.Value = "P7-4-6-18-0";
                        Temptod2md_h4.Attributes.Append(attributetod1mdd21);
                        attributetod1mdd = xml_doc.CreateAttribute("UNIT");
                        attributetod1mdd.Value = "k";
                        Temptod2md_h4.Attributes.Append(attributetod1mdd);
                        attributetod1mdd1 = xml_doc.CreateAttribute("VALUE");
                        hh1 = new string[0];


                        hh1 = tod2md[kh+4].Split(',');
                        if (hh1[0] != "00/00/00 00:00:00")
                        {
                            attributetod1mdd1.Value = hh1[0];
                        }
                        else
                        {
                            attributetod1mdd1.Value = "0";
                        }

                        Temptod2md_h4.Attributes.Append(attributetod1mdd1);
                        h4rtc.AppendChild(Temptod2md_h4);
                        ///tod3md///
                        attributetod1mdd2 = xml_doc.CreateAttribute("OCCDATE");
                        hh1 = new string[0];


                        hh1 = tod2md[kh+4].Split(',');
                        if (hh1[1] != "00/00/00 00:00:00")
                        {
                            attributetod1mdd2.Value = hh1[1];
                        }
                        else
                        {
                            attributetod1mdd2.Value = "00/00/00 00:00:00";
                        }

                        Temptod3md_h4.Attributes.Append(attributetod1mdd2);
                        attributeprmdtod121 = xml_doc.CreateAttribute("TOD");
                        attributeprmdtod121.Value = "3";
                        Temptod3md_h4.Attributes.Append(attributeprmdtod121);
                        attributetod1mdd21 = xml_doc.CreateAttribute("PARAMCODE");
                        attributetod1mdd21.Value = "P7-4-6-18-0";
                        Temptod3md_h4.Attributes.Append(attributetod1mdd21);
                        attributetod1mdd = xml_doc.CreateAttribute("UNIT");
                        attributetod1mdd.Value = "k";
                        Temptod3md_h4.Attributes.Append(attributetod1mdd);
                        attributetod1mdd1 = xml_doc.CreateAttribute("VALUE");
                        hh1 = new string[0];


                        hh1 = tod3md[kh+4].Split(',');
                        if (hh1[0] != "")
                        {
                            attributetod1mdd1.Value = hh1[0];
                        }
                        else
                        {
                            attributetod1mdd1.Value = "0";
                        }

                        Temptod3md_h4.Attributes.Append(attributetod1mdd1);
                        h4rtc.AppendChild(Temptod3md_h4);
                        ///tod4h1//
                        attributetod1mdd2 = xml_doc.CreateAttribute("OCCDATE");
                        hh1 = new string[0];


                        hh1 = tod4md[kh+4].Split(',');
                        if (hh1[1] != "00/00/00 00:00:00")
                        {
                            attributetod1mdd2.Value = hh1[1];
                        }
                        else
                        {
                            attributetod1mdd2.Value = "00/00/00 00:00:00";
                        }

                        Temptod4md_h4.Attributes.Append(attributetod1mdd2);
                        attributeprmdtod121 = xml_doc.CreateAttribute("TOD");
                        attributeprmdtod121.Value = "4";
                        Temptod4md_h4.Attributes.Append(attributeprmdtod121);
                        attributetod1mdd21 = xml_doc.CreateAttribute("PARAMCODE");
                        attributetod1mdd21.Value = "P7-4-6-18-0";
                        Temptod4md_h4.Attributes.Append(attributetod1mdd21);
                        attributetod1mdd = xml_doc.CreateAttribute("UNIT");
                        attributetod1mdd.Value = "k";
                        Temptod4md_h4.Attributes.Append(attributetod1mdd);
                        attributetod1mdd1 = xml_doc.CreateAttribute("VALUE");
                        hh1 = new string[0];


                        hh1 = tod4md[kh+4].Split(',');
                        if (hh1[0] != "")
                        {
                            attributetod1mdd1.Value = hh1[0];
                        }
                        else
                        {
                            attributetod1mdd1.Value = "0";
                        }

                        Temptod4md_h4.Attributes.Append(attributetod1mdd1);
                        h4rtc.AppendChild(Temptod4md_h4);
                        ///tod5md//
                        attributetod1mdd2 = xml_doc.CreateAttribute("OCCDATE");
                        hh1 = new string[0];


                        hh1 = tod5md[kh+4].Split(',');
                        if (hh1[1] != "00/00/00 00:00:00")
                        {
                            attributetod1mdd2.Value = hh1[1];
                        }
                        else
                        {
                            attributetod1mdd2.Value = "00/00/00 00:00:00";
                        }

                        Temptod5md_h4.Attributes.Append(attributetod1mdd2);
                        attributeprmdtod121 = xml_doc.CreateAttribute("TOD");
                        attributeprmdtod121.Value = "5";
                        Temptod5md_h4.Attributes.Append(attributeprmdtod121);
                        attributetod1mdd21 = xml_doc.CreateAttribute("PARAMCODE");
                        attributetod1mdd21.Value = "P7-4-6-18-0";
                        Temptod5md_h4.Attributes.Append(attributetod1mdd21);
                        attributetod1mdd = xml_doc.CreateAttribute("UNIT");
                        attributetod1mdd.Value = "k";
                        Temptod5md_h4.Attributes.Append(attributetod1mdd);
                        attributetod1mdd1 = xml_doc.CreateAttribute("VALUE");
                        hh1 = new string[0];


                        hh1 = tod5md[kh+4].Split(',');
                        if (hh1[0] != "")
                        {
                            attributetod1mdd1.Value = hh1[0];
                        }
                        else
                        {
                            attributetod1mdd1.Value = "0";
                        }

                        Temptod5md_h4.Attributes.Append(attributetod1mdd1);
                        h4rtc.AppendChild(Temptod5md_h4);
                        ///tod6h1//
                        attributetod1mdd2 = xml_doc.CreateAttribute("OCCDATE");
                        hh1 = new string[0];


                        hh1 = tod6md[kh+4].Split(',');
                        if (hh1[1] != "00/00/00 00:00:00")
                        {
                            attributetod1mdd2.Value = hh1[1];
                        }
                        else
                        {
                            attributetod1mdd2.Value = "00/00/00 00:00:00";
                        }

                        Temptod6md_h4.Attributes.Append(attributetod1mdd2);
                        attributeprmdtod121 = xml_doc.CreateAttribute("TOD");
                        attributeprmdtod121.Value = "6";
                        Temptod6md_h4.Attributes.Append(attributeprmdtod121);
                        attributetod1mdd21 = xml_doc.CreateAttribute("PARAMCODE");
                        attributetod1mdd21.Value = "P7-4-6-18-0";
                        Temptod6md_h4.Attributes.Append(attributetod1mdd21);
                        attributetod1mdd = xml_doc.CreateAttribute("UNIT");
                        attributetod1mdd.Value = "k";
                        Temptod6md_h4.Attributes.Append(attributetod1mdd);
                        attributetod1mdd1 = xml_doc.CreateAttribute("VALUE");
                        hh1 = new string[0];


                        hh1 = tod6md[kh+4].Split(',');
                        if (hh1[0] != "")
                        {
                            attributetod1mdd1.Value = hh1[0];
                        }
                        else
                        {
                            attributetod1mdd1.Value = "0";
                        }

                        Temptod6md_h4.Attributes.Append(attributetod1mdd1);
                        h4rtc.AppendChild(Temptod6md_h4);
                    }
                    ///d3-05//
                   // if (md[kh+5].Length > 5 && md[kh+5] != "")
                        if (md[kh + 5] != "")
                    {
                        attributert = xml_doc.CreateAttribute("DATETIME");
                        hh1 = new string[0];


                        hh1 = md[kh+4].Split(',');
                        if (hh1[1] != "00/00/00 00:00:00")
                        {
                            attributert.Value = hh1[1];
                        }
                        else
                        {
                            attributert.Value = "00/00/00 00:00:00";
                        }
                        // attributert.Value = md[4].Substring(h, 8) + "00:00"; ;
                        h5rtc.Attributes.Append(attributert);
                        attribute1rt = xml_doc.CreateAttribute("MECHANSIM");
                        attribute1rt.Value = "AUTO";
                        h5rtc.Attributes.Append(attribute1rt);
                        //Meter31.AppendChild(prsntrtc);
                        Meter31.AppendChild(h5rtc);
                        attributert2 = xml_doc.CreateAttribute("DATETIME");
                        hh1 = new string[0];


                        hh1 = md[kh+5].Split(',');
                        if (hh1[1] != "00/00/00 00:00:00")
                        {
                            attributert2.Value = hh1[1];
                        }
                        else
                        {
                            attributert2.Value = "00/00/00 00:00:00";
                        }
                        //  attributert2.Value = md[5].Substring(h, 8) + "00:00"; ;
                        h5rtc2.Attributes.Append(attributert2);
                        attribute1rt2 = xml_doc.CreateAttribute("MECHANSIM");
                        attribute1rt2.Value = "AUTO";
                        h5rtc2.Attributes.Append(attribute1rt2);
                        h5rtc.AppendChild(h5rtc2);

                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P7-1-5-0-0";
                        TempkWh_H5.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "k";
                        TempkWh_H5.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        if (kwh[kh+5].Length > 0 && kwh[kh+5] != "")
                        {
                            attributeprkwh1.Value = kwh[kh + 5];
                        }
                        else
                        {
                            attributeprkwh1.Value = "0.00";
                        }
                        TempkWh_H5.Attributes.Append(attributeprkwh1);
                        h5rtc.AppendChild(TempkWh_H5);
                        ///tod1kwh
                        attributeprkwhtod121 = xml_doc.CreateAttribute("TOD");
                        attributeprkwhtod121.Value = "1";
                        Temptod1kwh_h5.Attributes.Append(attributeprkwhtod121);
                        attributeprkwhtod12 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwhtod12.Value = "P7-1-18-0-0";
                        Temptod1kwh_h5.Attributes.Append(attributeprkwhtod12);
                        attributeprkwhtod1 = xml_doc.CreateAttribute("UNIT");
                        attributeprkwhtod1.Value = "k";
                        Temptod1kwh_h5.Attributes.Append(attributeprkwhtod1);
                        attributeprkwhtod11 = xml_doc.CreateAttribute("VALUE");
                        if (tod1kwh[kh + 5].Length > 0 && tod1kwh[kh + 5] != "")
                        {
                            attributeprkwhtod11.Value = tod1kwh[kh + 5];
                        }
                        else
                        {
                            attributeprkwhtod11.Value = "0.00";
                        }
                        Temptod1kwh_h5.Attributes.Append(attributeprkwhtod11);
                        h5rtc.AppendChild(Temptod1kwh_h5);
                        ///tod2kwh
                        attributeprkwhtod121 = xml_doc.CreateAttribute("TOD");
                        attributeprkwhtod121.Value = "2";
                        Temptod2kwh_h5.Attributes.Append(attributeprkwhtod121);
                        attributeprkwhtod12 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwhtod12.Value = "P7-1-18-0-0";
                        Temptod2kwh_h5.Attributes.Append(attributeprkwhtod12);
                        attributeprkwhtod1 = xml_doc.CreateAttribute("UNIT");
                        attributeprkwhtod1.Value = "k";
                        Temptod2kwh_h5.Attributes.Append(attributeprkwhtod1);
                        attributeprkwhtod11 = xml_doc.CreateAttribute("VALUE");
                        if (tod2kwh[kh + 5].Length > 0 && tod2kwh[kh + 5] != "")
                        {
                            attributeprkwhtod11.Value = tod2kwh[kh + 5];
                        }
                        else
                        {
                            attributeprkwhtod11.Value = "0.00";
                        }
                        Temptod2kwh_h5.Attributes.Append(attributeprkwhtod11);
                        h5rtc.AppendChild(Temptod2kwh_h5);
                        ///tod3kwh
                        attributeprkwhtod121 = xml_doc.CreateAttribute("TOD");
                        attributeprkwhtod121.Value = "3";
                        Temptod3kwh_h5.Attributes.Append(attributeprkwhtod121);
                        attributeprkwhtod12 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwhtod12.Value = "P7-1-18-0-0";
                        Temptod3kwh_h5.Attributes.Append(attributeprkwhtod12);
                        attributeprkwhtod1 = xml_doc.CreateAttribute("UNIT");
                        attributeprkwhtod1.Value = "k";
                        Temptod3kwh_h5.Attributes.Append(attributeprkwhtod1);
                        attributeprkwhtod11 = xml_doc.CreateAttribute("VALUE");
                        if (tod3kwh[kh + 5].Length > 0 && tod3kwh[kh + 5] != "")
                        {
                            attributeprkwhtod11.Value = tod3kwh[kh + 5];
                        }
                        else
                        {
                            attributeprkwhtod11.Value = "0.00";
                        }
                        Temptod3kwh_h5.Attributes.Append(attributeprkwhtod11);
                        h5rtc.AppendChild(Temptod3kwh_h5);
                        ///tod4kwh
                        attributeprkwhtod121 = xml_doc.CreateAttribute("TOD");
                        attributeprkwhtod121.Value = "4";
                        Temptod4kwh_h5.Attributes.Append(attributeprkwhtod121);
                        attributeprkwhtod12 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwhtod12.Value = "P7-1-18-0-0";
                        Temptod4kwh_h5.Attributes.Append(attributeprkwhtod12);
                        attributeprkwhtod1 = xml_doc.CreateAttribute("UNIT");
                        attributeprkwhtod1.Value = "k";
                        Temptod4kwh_h5.Attributes.Append(attributeprkwhtod1);
                        attributeprkwhtod11 = xml_doc.CreateAttribute("VALUE");
                        if (tod4kwh[kh + 5].Length > 0 && tod4kwh[kh + 5] != "")
                        {
                            attributeprkwhtod11.Value = tod4kwh[kh + 5];
                        }
                        else
                        {
                            attributeprkwhtod11.Value = "0.00";
                        }
                        Temptod4kwh_h5.Attributes.Append(attributeprkwhtod11);
                        h5rtc.AppendChild(Temptod4kwh_h5);
                        ///tod5kwh
                        attributeprkwhtod121 = xml_doc.CreateAttribute("TOD");
                        attributeprkwhtod121.Value = "5";
                        Temptod5kwh_h5.Attributes.Append(attributeprkwhtod121);
                        attributeprkwhtod12 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwhtod12.Value = "P7-1-18-0-0";
                        Temptod5kwh_h5.Attributes.Append(attributeprkwhtod12);
                        attributeprkwhtod1 = xml_doc.CreateAttribute("UNIT");
                        attributeprkwhtod1.Value = "k";
                        Temptod5kwh_h5.Attributes.Append(attributeprkwhtod1);
                        attributeprkwhtod11 = xml_doc.CreateAttribute("VALUE");
                        if (tod5kwh[kh + 5].Length > 0 && tod5kwh[kh + 5] != "")
                        {
                            attributeprkwhtod11.Value = tod5kwh[kh + 5];
                        }
                        else
                        {
                            attributeprkwhtod11.Value = "0.00";
                        }
                        Temptod5kwh_h5.Attributes.Append(attributeprkwhtod11);
                        h5rtc.AppendChild(Temptod5kwh_h5);
                        ///tod6kwh
                        attributeprkwhtod121 = xml_doc.CreateAttribute("TOD");
                        attributeprkwhtod121.Value = "6";
                        Temptod6kwh_h5.Attributes.Append(attributeprkwhtod121);
                        attributeprkwhtod12 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwhtod12.Value = "P7-1-18-0-0";
                        Temptod6kwh_h5.Attributes.Append(attributeprkwhtod12);
                        attributeprkwhtod1 = xml_doc.CreateAttribute("UNIT");
                        attributeprkwhtod1.Value = "k";
                        Temptod6kwh_h5.Attributes.Append(attributeprkwhtod1);
                        attributeprkwhtod11 = xml_doc.CreateAttribute("VALUE");
                        if (tod6kwh[kh + 5].Length > 0 && tod6kwh[kh + 5] != "")
                        {
                            attributeprkwhtod11.Value = tod6kwh[kh + 5];
                        }
                        else
                        {
                            attributeprkwhtod11.Value = "0.00";
                        }
                        Temptod6kwh_h5.Attributes.Append(attributeprkwhtod11);
                        h5rtc.AppendChild(Temptod6kwh_h5);
                        ///h1md
                        attributeprmdd2 = xml_doc.CreateAttribute("OCCDATE");
                        hh1 = new string[0];


                        hh1 = md[kh + 5].Split(',');
                        if (hh1[1] != "00/00/00 00:00:00")
                        {
                            attributeprmdd2.Value = hh1[1];
                        }
                        else
                        {
                            attributeprmdd2.Value = "00/00/00 00:00:00";
                        }

                        Tempmd_H5.Attributes.Append(attributeprmdd2);
                        attributeprmd2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprmd2.Value = "P7-4-6-18-0";
                        Tempmd_H5.Attributes.Append(attributeprmd2);
                        attributeprmd = xml_doc.CreateAttribute("UNIT");
                        attributeprmd.Value = "k";
                        Tempmd_H5.Attributes.Append(attributeprmd);
                        attributeprmd1 = xml_doc.CreateAttribute("VALUE");
                        hh1 = new string[0];


                        hh1 = md[kh + 5].Split(',');
                        if (hh1[0] != "")
                        {
                            attributeprmd1.Value = hh1[0];
                        }
                        else
                        {
                            attributeprmd1.Value = "0";
                        }

                        Tempmd_H5.Attributes.Append(attributeprmd1);
                        h5rtc.AppendChild(Tempmd_H5);
                        //tod1md//
                        attributetod1mdd2 = xml_doc.CreateAttribute("OCCDATE");
                        hh1 = new string[0];


                        hh1 = tod1md[kh + 5].Split(',');
                        if (hh1[1] != "00/00/00 00:00:00")
                        {
                            attributetod1mdd2.Value = hh1[1];
                        }
                        else
                        {
                            attributetod1mdd2.Value = "00/00/00 00:00:00";
                        }

                        Temptod1md_h5.Attributes.Append(attributetod1mdd2);
                        attributeprmdtod121 = xml_doc.CreateAttribute("TOD");
                        attributeprmdtod121.Value = "1";
                        Temptod1md_h5.Attributes.Append(attributeprmdtod121);
                        attributetod1mdd21 = xml_doc.CreateAttribute("PARAMCODE");
                        attributetod1mdd21.Value = "P7-4-6-18-0";
                        Temptod1md_h5.Attributes.Append(attributetod1mdd21);
                        attributetod1mdd = xml_doc.CreateAttribute("UNIT");
                        attributetod1mdd.Value = "k";
                        Temptod1md_h5.Attributes.Append(attributetod1mdd);
                        attributetod1mdd1 = xml_doc.CreateAttribute("VALUE");
                        hh1 = new string[0];


                        hh1 = tod1md[kh + 5].Split(',');
                        if (hh1[0] != "")
                        {
                            attributetod1mdd1.Value = hh1[0];
                        }
                        else
                        {
                            attributetod1mdd1.Value = "0";
                        }

                        Temptod1md_h5.Attributes.Append(attributetod1mdd1);
                        h5rtc.AppendChild(Temptod1md_h5);
                        ///tod2h1//
                        attributetod1mdd2 = xml_doc.CreateAttribute("OCCDATE");
                        hh1 = new string[0];


                        hh1 = tod2md[kh + 5].Split(',');
                        if (hh1[1] != "00/00/00 00:00:00")
                        {
                            attributetod1mdd2.Value = hh1[1];
                        }
                        else
                        {
                            attributetod1mdd2.Value = "00/00/00 00:00:00";
                        }

                        Temptod2md_h5.Attributes.Append(attributetod1mdd2);
                        attributeprmdtod121 = xml_doc.CreateAttribute("TOD");
                        attributeprmdtod121.Value = "2";
                        Temptod2md_h5.Attributes.Append(attributeprmdtod121);
                        attributetod1mdd21 = xml_doc.CreateAttribute("PARAMCODE");
                        attributetod1mdd21.Value = "P7-4-6-18-0";
                        Temptod2md_h5.Attributes.Append(attributetod1mdd21);
                        attributetod1mdd = xml_doc.CreateAttribute("UNIT");
                        attributetod1mdd.Value = "k";
                        Temptod2md_h5.Attributes.Append(attributetod1mdd);
                        attributetod1mdd1 = xml_doc.CreateAttribute("VALUE");
                        hh1 = new string[0];


                        hh1 = tod2md[kh + 5].Split(',');
                        if (hh1[0] != "00/00/00 00:00:00")
                        {
                            attributetod1mdd1.Value = hh1[0];
                        }
                        else
                        {
                            attributetod1mdd1.Value = "0";
                        }

                        Temptod2md_h5.Attributes.Append(attributetod1mdd1);
                        h5rtc.AppendChild(Temptod2md_h5);
                        //tod3md//
                        attributetod1mdd2 = xml_doc.CreateAttribute("OCCDATE");
                        hh1 = new string[0];


                        hh1 = tod3md[kh + 5].Split(',');
                        if (hh1[1] != "00/00/00 00:00:00")
                        {
                            attributetod1mdd2.Value = hh1[1];
                        }
                        else
                        {
                            attributetod1mdd2.Value = "00/00/00 00:00:00";
                        }

                        Temptod3md_h5.Attributes.Append(attributetod1mdd2);
                        attributeprmdtod121 = xml_doc.CreateAttribute("TOD");
                        attributeprmdtod121.Value = "3";
                        Temptod3md_h5.Attributes.Append(attributeprmdtod121);
                        attributetod1mdd21 = xml_doc.CreateAttribute("PARAMCODE");
                        attributetod1mdd21.Value = "P7-4-6-18-0";
                        Temptod3md_h5.Attributes.Append(attributetod1mdd21);
                        attributetod1mdd = xml_doc.CreateAttribute("UNIT");
                        attributetod1mdd.Value = "k";
                        Temptod3md_h5.Attributes.Append(attributetod1mdd);
                        attributetod1mdd1 = xml_doc.CreateAttribute("VALUE");
                        hh1 = new string[0];


                        hh1 = tod3md[kh + 5].Split(',');
                        if (hh1[0] != "")
                        {
                            attributetod1mdd1.Value = hh1[0];
                        }
                        else
                        {
                            attributetod1mdd1.Value = "0";
                        }

                        Temptod3md_h5.Attributes.Append(attributetod1mdd1);
                        h5rtc.AppendChild(Temptod3md_h5);
                        ///tod4h1//
                        attributetod1mdd2 = xml_doc.CreateAttribute("OCCDATE");
                        hh1 = new string[0];


                        hh1 = tod4md[kh + 5].Split(',');
                        if (hh1[1] != "00/00/00 00:00:00")
                        {
                            attributetod1mdd2.Value = hh1[1];
                        }
                        else
                        {
                            attributetod1mdd2.Value = "00/00/00 00:00:00";
                        }

                        Temptod4md_h5.Attributes.Append(attributetod1mdd2);
                        attributeprmdtod121 = xml_doc.CreateAttribute("TOD");
                        attributeprmdtod121.Value = "4";
                        Temptod4md_h5.Attributes.Append(attributeprmdtod121);
                        attributetod1mdd21 = xml_doc.CreateAttribute("PARAMCODE");
                        attributetod1mdd21.Value = "P7-4-6-18-0";
                        Temptod4md_h5.Attributes.Append(attributetod1mdd21);
                        attributetod1mdd = xml_doc.CreateAttribute("UNIT");
                        attributetod1mdd.Value = "k";
                        Temptod4md_h5.Attributes.Append(attributetod1mdd);
                        attributetod1mdd1 = xml_doc.CreateAttribute("VALUE");
                        hh1 = new string[0];


                        hh1 = tod4md[kh + 5].Split(',');
                        if (hh1[0] != "")
                        {
                            attributetod1mdd1.Value = hh1[0];
                        }
                        else
                        {
                            attributetod1mdd1.Value = "0";
                        }

                        Temptod4md_h5.Attributes.Append(attributetod1mdd1);
                        h5rtc.AppendChild(Temptod4md_h5);
                        //tod5md//
                        attributetod1mdd2 = xml_doc.CreateAttribute("OCCDATE");
                        hh1 = new string[0];


                        hh1 = tod5md[kh + 5].Split(',');
                        if (hh1[1] != "00/00/00 00:00:00")
                        {
                            attributetod1mdd2.Value = hh1[1];
                        }
                        else
                        {
                            attributetod1mdd2.Value = "00/00/00 00:00:00";
                        }

                        Temptod5md_h5.Attributes.Append(attributetod1mdd2);
                        attributeprmdtod121 = xml_doc.CreateAttribute("TOD");
                        attributeprmdtod121.Value = "5";
                        Temptod5md_h5.Attributes.Append(attributeprmdtod121);
                        attributetod1mdd21 = xml_doc.CreateAttribute("PARAMCODE");
                        attributetod1mdd21.Value = "P7-4-6-18-0";
                        Temptod5md_h5.Attributes.Append(attributetod1mdd21);
                        attributetod1mdd = xml_doc.CreateAttribute("UNIT");
                        attributetod1mdd.Value = "k";
                        Temptod5md_h5.Attributes.Append(attributetod1mdd);
                        attributetod1mdd1 = xml_doc.CreateAttribute("VALUE");
                        hh1 = new string[0];


                        hh1 = tod5md[kh + 5].Split(',');
                        if (hh1[0] != "")
                        {
                            attributetod1mdd1.Value = hh1[0];
                        }
                        else
                        {
                            attributetod1mdd1.Value = "0";
                        }

                        Temptod5md_h5.Attributes.Append(attributetod1mdd1);
                        h5rtc.AppendChild(Temptod5md_h5);
                        ///tod6h1//
                        attributetod1mdd2 = xml_doc.CreateAttribute("OCCDATE");
                        hh1 = new string[0];


                        hh1 = tod6md[kh + 5].Split(',');
                        if (hh1[1] != "00/00/00 00:00:00")
                        {
                            attributetod1mdd2.Value = hh1[1];
                        }
                        else
                        {
                            attributetod1mdd2.Value = "00/00/00 00:00:00";
                        }

                        Temptod6md_h5.Attributes.Append(attributetod1mdd2);
                        attributeprmdtod121 = xml_doc.CreateAttribute("TOD");
                        attributeprmdtod121.Value = "6";
                        Temptod6md_h5.Attributes.Append(attributeprmdtod121);
                        attributetod1mdd21 = xml_doc.CreateAttribute("PARAMCODE");
                        attributetod1mdd21.Value = "P7-4-6-18-0";
                        Temptod6md_h5.Attributes.Append(attributetod1mdd21);
                        attributetod1mdd = xml_doc.CreateAttribute("UNIT");
                        attributetod1mdd.Value = "k";
                        Temptod6md_h5.Attributes.Append(attributetod1mdd);
                        attributetod1mdd1 = xml_doc.CreateAttribute("VALUE");
                        hh1 = new string[0];


                        hh1 = tod6md[kh + 5].Split(',');
                        if (hh1[0] != "")
                        {
                            attributetod1mdd1.Value = hh1[0];
                        }
                        else
                        {
                            attributetod1mdd1.Value = "0";
                        }

                        Temptod6md_h5.Attributes.Append(attributetod1mdd1);
                        h5rtc.AppendChild(Temptod6md_h5);
                    }
                    ///d3-06//
                  //  if (md[kh+6].Length > 6 && md[kh + 6] != "")
                        if ( md[kh + 6] != "")
                    {
                        attributert = xml_doc.CreateAttribute("DATETIME");
                        hh1 = new string[0];


                        hh1 = md[kh + 5].Split(',');
                        if (hh1[1] != "00/00/00 00:00:00")
                        {
                            attributert.Value = hh1[1];
                        }
                        else
                        {
                            attributert.Value = "00/00/00 00:00:00";
                        }
                        //  attributert.Value = md[5].Substring(h, 8) + "00:00"; ;
                        h6rtc.Attributes.Append(attributert);
                        attribute1rt = xml_doc.CreateAttribute("MECHANSIM");
                        attribute1rt.Value = "AUTO";
                        h6rtc.Attributes.Append(attribute1rt);
                        //Meter31.AppendChild(prsntrtc);
                        Meter31.AppendChild(h6rtc);
                        attributert2 = xml_doc.CreateAttribute("DATETIME");
                        hh1 = new string[0];


                        hh1 = md[kh + 6].Split(',');
                        if (hh1[1] != "00/00/00 00:00:00")
                        {
                            attributert2.Value = hh1[1];
                        }
                        else
                        {
                            attributert2.Value = "00/00/00 00:00:00";
                        }
                        //   attributert2.Value = md[6].Substring(h, 8) + "00:00"; ;
                        h6rtc2.Attributes.Append(attributert2);
                        attribute1rt2 = xml_doc.CreateAttribute("MECHANSIM");
                        attribute1rt2.Value = "AUTO";
                        h6rtc2.Attributes.Append(attribute1rt2);
                        h6rtc.AppendChild(h6rtc2);

                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P7-1-5-0-0";
                        TempkWh_H6.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "k";
                        TempkWh_H6.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        if (kwh[kh + 6].Length > 0 && kwh[kh + 6] != "")
                        {
                            attributeprkwh1.Value = kwh[kh + 6];
                        }
                        else
                        {
                            attributeprkwh1.Value = "0.00";
                        }
                        TempkWh_H6.Attributes.Append(attributeprkwh1);
                        h6rtc.AppendChild(TempkWh_H6);
                        ///tod1kwh
                        attributeprkwhtod121 = xml_doc.CreateAttribute("TOD");
                        attributeprkwhtod121.Value = "1";
                        Temptod1kwh_h6.Attributes.Append(attributeprkwhtod121);
                        attributeprkwhtod12 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwhtod12.Value = "P7-1-18-0-0";
                        Temptod1kwh_h6.Attributes.Append(attributeprkwhtod12);
                        attributeprkwhtod1 = xml_doc.CreateAttribute("UNIT");
                        attributeprkwhtod1.Value = "k";
                        Temptod1kwh_h6.Attributes.Append(attributeprkwhtod1);
                        attributeprkwhtod11 = xml_doc.CreateAttribute("VALUE");
                        if (tod1kwh[kh + 6].Length > 0 && tod1kwh[kh + 6] != "")
                        {
                            attributeprkwhtod11.Value = tod1kwh[kh + 6];
                        }
                        else
                        {
                            attributeprkwhtod11.Value = "0.00";
                        }
                        Temptod1kwh_h6.Attributes.Append(attributeprkwhtod11);
                        h6rtc.AppendChild(Temptod1kwh_h6);
                        ///tod2kwh
                        attributeprkwhtod121 = xml_doc.CreateAttribute("TOD");
                        attributeprkwhtod121.Value = "2";
                        Temptod2kwh_h6.Attributes.Append(attributeprkwhtod121);
                        attributeprkwhtod12 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwhtod12.Value = "P7-1-18-0-0";
                        Temptod2kwh_h6.Attributes.Append(attributeprkwhtod12);
                        attributeprkwhtod1 = xml_doc.CreateAttribute("UNIT");
                        attributeprkwhtod1.Value = "k";
                        Temptod2kwh_h6.Attributes.Append(attributeprkwhtod1);
                        attributeprkwhtod11 = xml_doc.CreateAttribute("VALUE");
                        if (tod2kwh[kh + 6].Length > 0 && tod2kwh[kh + 6] != "")
                        {
                            attributeprkwhtod11.Value = tod2kwh[kh + 6];
                        }
                        else
                        {
                            attributeprkwhtod11.Value = "0.00";
                        }
                        Temptod2kwh_h6.Attributes.Append(attributeprkwhtod11);
                        h6rtc.AppendChild(Temptod2kwh_h6);
                        ///tod3kwh
                        attributeprkwhtod121 = xml_doc.CreateAttribute("TOD");
                        attributeprkwhtod121.Value = "3";
                        Temptod3kwh_h6.Attributes.Append(attributeprkwhtod121);
                        attributeprkwhtod12 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwhtod12.Value = "P7-1-18-0-0";
                        Temptod3kwh_h6.Attributes.Append(attributeprkwhtod12);
                        attributeprkwhtod1 = xml_doc.CreateAttribute("UNIT");
                        attributeprkwhtod1.Value = "k";
                        Temptod3kwh_h6.Attributes.Append(attributeprkwhtod1);
                        attributeprkwhtod11 = xml_doc.CreateAttribute("VALUE");
                        if (tod3kwh[kh + 6].Length > 0 && tod3kwh[kh + 6] != "")
                        {
                            attributeprkwhtod11.Value = tod3kwh[kh + 6];
                        }
                        else
                        {
                            attributeprkwhtod11.Value = "0.00";
                        }
                        Temptod3kwh_h6.Attributes.Append(attributeprkwhtod11);
                        h6rtc.AppendChild(Temptod3kwh_h6);
                        ///tod4kwh
                        attributeprkwhtod121 = xml_doc.CreateAttribute("TOD");
                        attributeprkwhtod121.Value = "4";
                        Temptod4kwh_h6.Attributes.Append(attributeprkwhtod121);
                        attributeprkwhtod12 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwhtod12.Value = "P7-1-18-0-0";
                        Temptod4kwh_h6.Attributes.Append(attributeprkwhtod12);
                        attributeprkwhtod1 = xml_doc.CreateAttribute("UNIT");
                        attributeprkwhtod1.Value = "k";
                        Temptod4kwh_h6.Attributes.Append(attributeprkwhtod1);
                        attributeprkwhtod11 = xml_doc.CreateAttribute("VALUE");
                        if (tod4kwh[kh + 6].Length > 0 && tod4kwh[kh + 6] != "")
                        {
                            attributeprkwhtod11.Value = tod4kwh[kh + 6];
                        }
                        else
                        {
                            attributeprkwhtod11.Value = "0.00";
                        }
                        Temptod4kwh_h6.Attributes.Append(attributeprkwhtod11);
                        h6rtc.AppendChild(Temptod4kwh_h6);
                        ///tod5kwh
                        attributeprkwhtod121 = xml_doc.CreateAttribute("TOD");
                        attributeprkwhtod121.Value = "5";
                        Temptod5kwh_h6.Attributes.Append(attributeprkwhtod121);
                        attributeprkwhtod12 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwhtod12.Value = "P7-1-18-0-0";
                        Temptod5kwh_h6.Attributes.Append(attributeprkwhtod12);
                        attributeprkwhtod1 = xml_doc.CreateAttribute("UNIT");
                        attributeprkwhtod1.Value = "k";
                        Temptod5kwh_h6.Attributes.Append(attributeprkwhtod1);
                        attributeprkwhtod11 = xml_doc.CreateAttribute("VALUE");
                        if (tod5kwh[kh + 6].Length > 0 && tod5kwh[kh + 6] != "")
                        {
                            attributeprkwhtod11.Value = tod5kwh[kh + 6];
                        }
                        else
                        {
                            attributeprkwhtod11.Value = "0.00";
                        }
                        Temptod5kwh_h6.Attributes.Append(attributeprkwhtod11);
                        h6rtc.AppendChild(Temptod5kwh_h6);
                        ///tod6kwh
                        attributeprkwhtod121 = xml_doc.CreateAttribute("TOD");
                        attributeprkwhtod121.Value = "6";
                        Temptod6kwh_h6.Attributes.Append(attributeprkwhtod121);
                        attributeprkwhtod12 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwhtod12.Value = "P7-1-18-0-0";
                        Temptod6kwh_h6.Attributes.Append(attributeprkwhtod12);
                        attributeprkwhtod1 = xml_doc.CreateAttribute("UNIT");
                        attributeprkwhtod1.Value = "k";
                        Temptod6kwh_h6.Attributes.Append(attributeprkwhtod1);
                        attributeprkwhtod11 = xml_doc.CreateAttribute("VALUE");
                        if (tod6kwh[kh + 6].Length > 0 && tod6kwh[kh + 6] != "")
                        {
                            attributeprkwhtod11.Value = tod6kwh[kh + 6];
                        }
                        else
                        {
                            attributeprkwhtod11.Value = "0.00";
                        }
                        Temptod6kwh_h6.Attributes.Append(attributeprkwhtod11);
                        h6rtc.AppendChild(Temptod6kwh_h6);
                        ///h1md
                        attributeprmdd2 = xml_doc.CreateAttribute("OCCDATE");
                        hh1 = new string[0];


                        hh1 = md[kh + 6].Split(',');
                        if (hh1[1] != "00/00/00 00:00:00")
                        {
                            attributeprmdd2.Value = hh1[1];
                        }
                        else
                        {
                            attributeprmdd2.Value = "00/00/00 00:00:00";
                        }

                        Tempmd_H6.Attributes.Append(attributeprmdd2);
                        attributeprmd2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprmd2.Value = "P7-4-6-18-0";
                        Tempmd_H6.Attributes.Append(attributeprmd2);
                        attributeprmd = xml_doc.CreateAttribute("UNIT");
                        attributeprmd.Value = "k";
                        Tempmd_H6.Attributes.Append(attributeprmd);
                        attributeprmd1 = xml_doc.CreateAttribute("VALUE");
                        hh1 = new string[0];


                        hh1 = md[kh + 6].Split(',');
                        if (hh1[0] != "")
                        {
                            attributeprmd1.Value = hh1[0];
                        }
                        else
                        {
                            attributeprmd1.Value = "0";
                        }

                        Tempmd_H6.Attributes.Append(attributeprmd1);
                        h6rtc.AppendChild(Tempmd_H6);
                        //tod1md//
                        attributetod1mdd2 = xml_doc.CreateAttribute("OCCDATE");
                        hh1 = new string[0];


                        hh1 = tod1md[kh + 6].Split(',');
                        if (hh1[1] != "00/00/00 00:00:00")
                        {
                            attributetod1mdd2.Value = hh1[1];
                        }
                        else
                        {
                            attributetod1mdd2.Value = "00/00/00 00:00:00";
                        }

                        Temptod1md_h6.Attributes.Append(attributetod1mdd2);
                        attributeprmdtod121 = xml_doc.CreateAttribute("TOD");
                        attributeprmdtod121.Value = "1";
                        Temptod1md_h6.Attributes.Append(attributeprmdtod121);
                        attributetod1mdd21 = xml_doc.CreateAttribute("PARAMCODE");
                        attributetod1mdd21.Value = "P7-4-6-18-0";
                        Temptod1md_h6.Attributes.Append(attributetod1mdd21);
                        attributetod1mdd = xml_doc.CreateAttribute("UNIT");
                        attributetod1mdd.Value = "k";
                        Temptod1md_h6.Attributes.Append(attributetod1mdd);
                        attributetod1mdd1 = xml_doc.CreateAttribute("VALUE");
                        hh1 = new string[0];


                        hh1 = tod1md[kh + 6].Split(',');
                        if (hh1[0] != "")
                        {
                            attributetod1mdd1.Value = hh1[0];
                        }
                        else
                        {
                            attributetod1mdd1.Value = "0";
                        }

                        Temptod1md_h6.Attributes.Append(attributetod1mdd1);
                        h6rtc.AppendChild(Temptod1md_h6);
                        ///tod2h1//
                        attributetod1mdd2 = xml_doc.CreateAttribute("OCCDATE");
                        hh1 = new string[0];


                        hh1 = tod2md[kh + 6].Split(',');
                        if (hh1[1] != "00/00/00 00:00:00")
                        {
                            attributetod1mdd2.Value = hh1[1];
                        }
                        else
                        {
                            attributetod1mdd2.Value = "00/00/00 00:00:00";
                        }

                        Temptod2md_h6.Attributes.Append(attributetod1mdd2);
                        attributeprmdtod121 = xml_doc.CreateAttribute("TOD");
                        attributeprmdtod121.Value = "2";
                        Temptod2md_h6.Attributes.Append(attributeprmdtod121);
                        attributetod1mdd21 = xml_doc.CreateAttribute("PARAMCODE");
                        attributetod1mdd21.Value = "P7-4-6-18-0";
                        Temptod2md_h6.Attributes.Append(attributetod1mdd21);
                        attributetod1mdd = xml_doc.CreateAttribute("UNIT");
                        attributetod1mdd.Value = "k";
                        Temptod2md_h6.Attributes.Append(attributetod1mdd);
                        attributetod1mdd1 = xml_doc.CreateAttribute("VALUE");
                        hh1 = new string[0];


                        hh1 = tod2md[kh + 6].Split(',');
                        if (hh1[0] != "")
                        {
                            attributetod1mdd1.Value = hh1[0];
                        }
                        else
                        {
                            attributetod1mdd1.Value = "0";
                        }

                        Temptod2md_h6.Attributes.Append(attributetod1mdd1);
                        h6rtc.AppendChild(Temptod2md_h6);
                        //tod3md//
                        attributetod1mdd2 = xml_doc.CreateAttribute("OCCDATE");
                        hh1 = new string[0];


                        hh1 = tod3md[kh + 6].Split(',');

                        if (hh1[1] != "00/00/00 00:00:00")
                        {
                            attributetod1mdd2.Value = hh1[1];
                        }
                        else
                        {
                            attributetod1mdd2.Value = "00/00/00 00:00:00";
                        }

                        Temptod3md_h6.Attributes.Append(attributetod1mdd2);
                        attributeprmdtod121 = xml_doc.CreateAttribute("TOD");
                        attributeprmdtod121.Value = "3";
                        Temptod3md_h6.Attributes.Append(attributeprmdtod121);
                        attributetod1mdd21 = xml_doc.CreateAttribute("PARAMCODE");
                        attributetod1mdd21.Value = "P7-4-6-18-0";
                        Temptod3md_h6.Attributes.Append(attributetod1mdd21);
                        attributetod1mdd = xml_doc.CreateAttribute("UNIT");
                        attributetod1mdd.Value = "k";
                        Temptod3md_h6.Attributes.Append(attributetod1mdd);
                        attributetod1mdd1 = xml_doc.CreateAttribute("VALUE");
                        hh1 = new string[0];


                        hh1 = tod3md[kh + 6].Split(',');
                        if (hh1[0] != "")
                        {
                            attributetod1mdd1.Value = hh1[0];
                        }
                        else
                        {
                            attributetod1mdd1.Value = "0";
                        }

                        Temptod3md_h6.Attributes.Append(attributetod1mdd1);
                        h6rtc.AppendChild(Temptod3md_h6);
                        ///tod4h1//
                        attributetod1mdd2 = xml_doc.CreateAttribute("OCCDATE");
                        hh1 = new string[0];


                        hh1 = tod4md[kh + 6].Split(',');
                        if (hh1[1] != "00/00/00 00:00:00")
                        {
                            attributetod1mdd2.Value = hh1[1];
                        }
                        else
                        {
                            attributetod1mdd2.Value = "00/00/00 00:00:00";
                        }

                        Temptod4md_h6.Attributes.Append(attributetod1mdd2);
                        attributeprmdtod121 = xml_doc.CreateAttribute("TOD");
                        attributeprmdtod121.Value = "2";
                        Temptod4md_h6.Attributes.Append(attributeprmdtod121);
                        attributetod1mdd21 = xml_doc.CreateAttribute("PARAMCODE");
                        attributetod1mdd21.Value = "P7-4-6-18-0";
                        Temptod4md_h6.Attributes.Append(attributetod1mdd21);
                        attributetod1mdd = xml_doc.CreateAttribute("UNIT");
                        attributetod1mdd.Value = "k";
                        Temptod4md_h6.Attributes.Append(attributetod1mdd);
                        attributetod1mdd1 = xml_doc.CreateAttribute("VALUE");
                        hh1 = new string[0];


                        hh1 = tod4md[kh + 6].Split(',');
                        if (hh1[0] != "")
                        {
                            attributetod1mdd1.Value = hh1[0];
                        }
                        else
                        {
                            attributetod1mdd1.Value = "0";
                        }

                        Temptod4md_h6.Attributes.Append(attributetod1mdd1);
                        h6rtc.AppendChild(Temptod4md_h6);
                        //tod5md//
                        attributetod1mdd2 = xml_doc.CreateAttribute("OCCDATE");
                        hh1 = new string[0];


                        hh1 = tod5md[kh + 6].Split(',');
                        if (hh1[1] != "00/00/00 00:00:00")
                        {
                            attributetod1mdd2.Value = hh1[1];
                        }
                        else
                        {
                            attributetod1mdd2.Value = "00/00/00 00:00:00";
                        }

                        Temptod5md_h6.Attributes.Append(attributetod1mdd2);
                        attributeprmdtod121 = xml_doc.CreateAttribute("TOD");
                        attributeprmdtod121.Value = "5";
                        Temptod5md_h6.Attributes.Append(attributeprmdtod121);
                        attributetod1mdd21 = xml_doc.CreateAttribute("PARAMCODE");
                        attributetod1mdd21.Value = "P7-4-6-18-0";
                        Temptod5md_h6.Attributes.Append(attributetod1mdd21);
                        attributetod1mdd = xml_doc.CreateAttribute("UNIT");
                        attributetod1mdd.Value = "k";
                        Temptod5md_h6.Attributes.Append(attributetod1mdd);
                        attributetod1mdd1 = xml_doc.CreateAttribute("VALUE");
                        hh1 = new string[0];


                        hh1 = tod5md[kh + 6].Split(',');
                        if (hh1[0] != "")
                        {
                            attributetod1mdd1.Value = hh1[0];
                        }
                        else
                        {
                            attributetod1mdd1.Value = "0";
                        }

                        Temptod5md_h6.Attributes.Append(attributetod1mdd1);
                        h6rtc.AppendChild(Temptod5md_h6);
                        ///tod6h1//
                        attributetod1mdd2 = xml_doc.CreateAttribute("OCCDATE");
                        hh1 = new string[0];


                        hh1 = tod6md[kh + 6].Split(',');
                        if (hh1[1] != "00/00/00 00:00:00")
                        {
                            attributetod1mdd2.Value = hh1[1];
                        }
                        else
                        {
                            attributetod1mdd2.Value = "00/00/00 00:00:00";
                        }

                        Temptod6md_h6.Attributes.Append(attributetod1mdd2);
                        attributeprmdtod121 = xml_doc.CreateAttribute("TOD");
                        attributeprmdtod121.Value = "6";
                        Temptod6md_h6.Attributes.Append(attributeprmdtod121);
                        attributetod1mdd21 = xml_doc.CreateAttribute("PARAMCODE");
                        attributetod1mdd21.Value = "P7-4-6-18-0";
                        Temptod6md_h6.Attributes.Append(attributetod1mdd21);
                        attributetod1mdd = xml_doc.CreateAttribute("UNIT");
                        attributetod1mdd.Value = "k";
                        Temptod6md_h6.Attributes.Append(attributetod1mdd);
                        attributetod1mdd1 = xml_doc.CreateAttribute("VALUE");
                        hh1 = new string[0];


                        hh1 = tod6md[kh + 6].Split(',');
                        if (hh1[0] != "")
                        {
                            attributetod1mdd1.Value = hh1[0];
                        }
                        else
                        {
                            attributetod1mdd1.Value = "0";
                        }

                        Temptod6md_h6.Attributes.Append(attributetod1mdd1);
                        h6rtc.AppendChild(Temptod6md_h6);
                       kh= kh + 7;
                    }
                }
                ///tamp/////
                int idd = j + 1;
                DataSet ds = new DataSet();
                DataTable dt = new DataTable();
                //for (int jj = 0; jj < index.Length; jj++)
                //{
               // string SQL = "SELECT [Event Type],[Event_Status],[Meter RTC],[Kwh],[Voltage],[Active ccurrent],[Event_Code],[Index],[VOLTAGE(Vr)],[CURRENT(Ir)] FROM Temper_statusSort WHERE Index = " + index[jj] + "";
                string SQL = "SELECT [Event Type],[Event_Status],[Real Time Clock (Date and Time)],[Cumulative Energy kWh],[Voltage],[Active ccurrent],[Event_Code],[Index],[Voltage Vr],[Current Ir] FROM Temper_statusSort WHERE Index = " + index[jj] + "";
                OleDbDataAdapter da = new OleDbDataAdapter(SQL, c);
              


              //  da.Fill(dt);
               da.Fill(ds,"Tamp11");
               SQL = "SELECT [Event Type],[Event_Status],[Real Time Clock (Date and Time)],[Cumulative Energy kWh],[Voltage],[Active ccurrent],[Event_Code],[Index],[Voltage Vr],[Current Ir] FROM Current_Temper_statusSort WHERE Index = " + index[jj] + "";
                da = new OleDbDataAdapter(SQL, c);

               //  da.Fill(dt);
               da.Fill(ds, "Tamp12");
               SQL = "SELECT [Event Type],[Event_Status],[Real Time Clock (Date and Time)],[Cumulative Energy kWh],[Voltage],[Active ccurrent],[Event_Code],[Index],[Voltage Vr],[Current Ir] FROM Voltage_Temper_statusSort WHERE Index = " + index[jj] + "";
               da = new OleDbDataAdapter(SQL, c);

               //  da.Fill(dt);
               da.Fill(ds, "Tamp13");
                int rowcnt = 0;
                Int32 ii = 0;
                while(ii<3)
                {
                    rowcnt=0;
              // while (rowcnt < dt.Rows.Count)
                  while (rowcnt < ds.Tables[ii].Rows.Count)
                  //  while (rowcnt < ds.Tables.Count)
                {

                    if (ds.Tables[ii].Rows[rowcnt][0].ToString() == "Neutral Missing" && ds.Tables[ii].Rows[rowcnt][1].ToString() == "Occurrence")
                  
                    {
                        attributert = xml_doc.CreateAttribute("CODE");
                        attributert.Value = ds.Tables[ii].Rows[rowcnt][6].ToString();
                        tamprtcneuoc.Attributes.Append(attributert);
                        attributeprkwh1 = xml_doc.CreateAttribute("STATUS");
                        attributeprkwh1.Value = "0";
                        tamprtcneuoc.Attributes.Append(attributeprkwh1);
                        attribute1rt = xml_doc.CreateAttribute("TIME");
                        attribute1rt.Value = ds.Tables[ii].Rows[rowcnt][2].ToString();
                        tamprtcneuoc.Attributes.Append(attribute1rt);
                        tampevent.AppendChild(tamprtcneuoc);

                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P1-1-1-1-0";
                        Tampsanpvolneuoc.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "V";
                        Tampsanpvolneuoc.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = ds.Tables[ii].Rows[rowcnt][4].ToString();
                        Tampsanpvolneuoc.Attributes.Append(attributeprkwh1);
                        tamprtcneuoc.AppendChild(Tampsanpvolneuoc);
                        ///rr//
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P1-1-1-1-0";
                        TampsanpvolneuocR.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "V";
                        TampsanpvolneuocR.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = ds.Tables[ii].Rows[rowcnt][8].ToString();
                        TampsanpvolneuocR.Attributes.Append(attributeprkwh1);
                        tamprtcneuoc.AppendChild(TampsanpvolneuocR);
                        ///
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P2-1-1-1-0";
                        Tampsanpcurrneuoc.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "A";
                        Tampsanpcurrneuoc.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = ds.Tables[ii].Rows[rowcnt][5].ToString();
                        Tampsanpcurrneuoc.Attributes.Append(attributeprkwh1);
                        tamprtcneuoc.AppendChild(Tampsanpcurrneuoc);
                        ///r
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P2-1-1-1-0";
                        TampsanpcurrneuocR.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "A";
                        TampsanpcurrneuocR.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = ds.Tables[ii].Rows[rowcnt][9].ToString();
                        TampsanpcurrneuocR.Attributes.Append(attributeprkwh1);
                        tamprtcneuoc.AppendChild(TampsanpcurrneuocR);

                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P7-1-13-2-0";
                        Tampsanpkwhneuoc.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "k";
                        Tampsanpkwhneuoc.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = ds.Tables[ii].Rows[rowcnt][3].ToString();
                        Tampsanpkwhneuoc.Attributes.Append(attributeprkwh1);
                        tamprtcneuoc.AppendChild(Tampsanpkwhneuoc);
                    }
                    if (ds.Tables[ii].Rows[rowcnt][0].ToString() == "Neutral Missing" && ds.Tables[ii].Rows[rowcnt][1].ToString() == "Restoration")
                    {
                        attributert = xml_doc.CreateAttribute("CODE");
                        attributert.Value = ds.Tables[ii].Rows[rowcnt][6].ToString();
                        tamprtcneure.Attributes.Append(attributert);
                        attributeprkwh1 = xml_doc.CreateAttribute("STATUS");
                        attributeprkwh1.Value = "1";
                        tamprtcneure.Attributes.Append(attributeprkwh1);
                        attribute1rt = xml_doc.CreateAttribute("TIME");
                        attribute1rt.Value = ds.Tables[ii].Rows[rowcnt][2].ToString();
                        tamprtcneure.Attributes.Append(attribute1rt);
                        tampevent.AppendChild(tamprtcneure);

                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P1-1-1-1-0";
                        Tampsanpvolneure.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "V";
                        Tampsanpvolneure.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = ds.Tables[ii].Rows[rowcnt][4].ToString();
                        Tampsanpvolneure.Attributes.Append(attributeprkwh1);
                        tamprtcneure.AppendChild(Tampsanpvolneure);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P1-1-1-1-0";
                        TampsanpvolneureR.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "Vr";
                        TampsanpvolneureR.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = ds.Tables[ii].Rows[rowcnt][8].ToString();
                        TampsanpvolneureR.Attributes.Append(attributeprkwh1);
                        tamprtcneure.AppendChild(TampsanpvolneureR);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P2-1-1-1-0";
                        Tampsanpcurrneure.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "A";
                        Tampsanpcurrneure.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = ds.Tables[ii].Rows[rowcnt][5].ToString();
                        Tampsanpcurrneure.Attributes.Append(attributeprkwh1);
                        tamprtcneure.AppendChild(Tampsanpcurrneure);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P2-1-1-1-0";
                        TampsanpcurrneureR.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "A";
                        TampsanpcurrneureR.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = ds.Tables[ii].Rows[rowcnt][9].ToString();
                        TampsanpcurrneureR.Attributes.Append(attributeprkwh1);
                        tamprtcneure.AppendChild(TampsanpcurrneureR);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P7-1-13-2-0";
                        Tampsanpkwhneure.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "k";
                        Tampsanpkwhneure.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = ds.Tables[ii].Rows[rowcnt][3].ToString();
                        Tampsanpkwhneure.Attributes.Append(attributeprkwh1);
                        tamprtcneure.AppendChild(Tampsanpkwhneure);
                    }

                    if (ds.Tables[ii].Rows[rowcnt][0].ToString() == "Neutral Disturbance" && ds.Tables[ii].Rows[rowcnt][1].ToString() == "Occurrence")
                    {
                        attributert = xml_doc.CreateAttribute("CODE");
                        attributert.Value = ds.Tables[ii].Rows[rowcnt][6].ToString();
                        tamprtcneudisoc.Attributes.Append(attributert);
                        attributeprkwh1 = xml_doc.CreateAttribute("STATUS");
                        attributeprkwh1.Value = "0";
                        tamprtcneudisoc.Attributes.Append(attributeprkwh1);
                        attribute1rt = xml_doc.CreateAttribute("TIME");
                        attribute1rt.Value = ds.Tables[ii].Rows[rowcnt][2].ToString();
                        tamprtcneudisoc.Attributes.Append(attribute1rt);
                        tampevent.AppendChild(tamprtcneudisoc);

                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P1-1-1-1-0";
                        Tampsanpvolneudisoc.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "V";
                        Tampsanpvolneudisoc.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = ds.Tables[ii].Rows[rowcnt][4].ToString();
                        Tampsanpvolneudisoc.Attributes.Append(attributeprkwh1);
                        tamprtcneudisoc.AppendChild(Tampsanpvolneudisoc);
                        ///rr//
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P1-1-1-1-0";
                        TampsanpvolneudisocR.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "V";
                        TampsanpvolneudisocR.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = ds.Tables[ii].Rows[rowcnt][8].ToString();
                        TampsanpvolneudisocR.Attributes.Append(attributeprkwh1);
                        tamprtcneudisoc.AppendChild(TampsanpvolneudisocR);
                        ///
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P2-1-1-1-0";
                        Tampsanpcurrneudisoc.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "A";
                        Tampsanpcurrneudisoc.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = ds.Tables[ii].Rows[rowcnt][5].ToString();
                        Tampsanpcurrneudisoc.Attributes.Append(attributeprkwh1);
                        tamprtcneudisoc.AppendChild(Tampsanpcurrneudisoc);
                        ///r
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P2-1-1-1-0";
                        TampsanpcurrneudisocR.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "A";
                        TampsanpcurrneudisocR.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = ds.Tables[ii].Rows[rowcnt][9].ToString();
                        TampsanpcurrneudisocR.Attributes.Append(attributeprkwh1);
                        tamprtcneudisoc.AppendChild(TampsanpcurrneudisocR);

                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P7-1-13-2-0";
                        Tampsanpkwhneudisoc.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "k";
                        Tampsanpkwhneudisoc.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = ds.Tables[ii].Rows[rowcnt][3].ToString();
                        Tampsanpkwhneudisoc.Attributes.Append(attributeprkwh1);
                        tamprtcneudisoc.AppendChild(Tampsanpkwhneudisoc);
                    }
                    if (ds.Tables[ii].Rows[rowcnt][0].ToString() == "Neutral Disturbance" && ds.Tables[ii].Rows[rowcnt][1].ToString() == "Restoration")
                    {
                        attributert = xml_doc.CreateAttribute("CODE");
                        attributert.Value = ds.Tables[ii].Rows[rowcnt][6].ToString();
                        tamprtcneudisre.Attributes.Append(attributert);
                        attributeprkwh1 = xml_doc.CreateAttribute("STATUS");
                        attributeprkwh1.Value = "1";
                        tamprtcneudisre.Attributes.Append(attributeprkwh1);
                        attribute1rt = xml_doc.CreateAttribute("TIME");
                        attribute1rt.Value = ds.Tables[ii].Rows[rowcnt][2].ToString();
                        tamprtcneudisre.Attributes.Append(attribute1rt);
                        tampevent.AppendChild(tamprtcneudisre);

                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P1-1-1-1-0";
                        Tampsanpvolneudisre.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "V";
                        Tampsanpvolneudisre.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = ds.Tables[ii].Rows[rowcnt][4].ToString();
                        Tampsanpvolneudisre.Attributes.Append(attributeprkwh1);
                        tamprtcneudisre.AppendChild(Tampsanpvolneudisre);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P1-1-1-1-0";
                        TampsanpvolneudisreR.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "Vr";
                        TampsanpvolneudisreR.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = ds.Tables[ii].Rows[rowcnt][8].ToString();
                        TampsanpvolneudisreR.Attributes.Append(attributeprkwh1);
                        tamprtcneudisre.AppendChild(TampsanpvolneudisreR);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P2-1-1-1-0";
                        Tampsanpcurrneudisre.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "A";
                        Tampsanpcurrneudisre.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = ds.Tables[ii].Rows[rowcnt][5].ToString();
                        Tampsanpcurrneudisre.Attributes.Append(attributeprkwh1);
                        tamprtcneudisre.AppendChild(Tampsanpcurrneudisre);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P2-1-1-1-0";
                        TampsanpcurrneudisreR.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "A";
                        TampsanpcurrneudisreR.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = ds.Tables[ii].Rows[rowcnt][9].ToString();
                        TampsanpcurrneudisreR.Attributes.Append(attributeprkwh1);
                        tamprtcneudisre.AppendChild(TampsanpcurrneudisreR);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P7-1-13-2-0";
                        Tampsanpkwhneudisre.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "k";
                        Tampsanpkwhneudisre.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = ds.Tables[ii].Rows[rowcnt][3].ToString();
                        Tampsanpkwhneudisre.Attributes.Append(attributeprkwh1);
                        tamprtcneudisre.AppendChild(Tampsanpkwhneudisre);
                    }




                    if (ds.Tables[ii].Rows[rowcnt][0].ToString() == "B-Phase-VT Link Missing" && ds.Tables[ii].Rows[rowcnt][1].ToString() == "Occurrence")
                    {
                        attributert = xml_doc.CreateAttribute("CODE");
                        attributert.Value = ds.Tables[ii].Rows[rowcnt][6].ToString();
                        tamprtcBVTLINKoc.Attributes.Append(attributert);
                        attributeprkwh1 = xml_doc.CreateAttribute("STATUS");
                        attributeprkwh1.Value = "0";
                        tamprtcBVTLINKoc.Attributes.Append(attributeprkwh1);
                        attribute1rt = xml_doc.CreateAttribute("TIME");
                        attribute1rt.Value = ds.Tables[ii].Rows[rowcnt][2].ToString();
                        tamprtcBVTLINKoc.Attributes.Append(attribute1rt);
                        tampevent.AppendChild(tamprtcBVTLINKoc);

                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P1-1-1-1-0";
                        TampsanpvolBVTLINKoc.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "V";
                        TampsanpvolBVTLINKoc.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = ds.Tables[ii].Rows[rowcnt][4].ToString();
                        TampsanpvolBVTLINKoc.Attributes.Append(attributeprkwh1);
                        tamprtcBVTLINKoc.AppendChild(TampsanpvolBVTLINKoc);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P1-1-1-1-0";
                        TampsanpvolBVTLINKocR.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "Vr";
                        TampsanpvolBVTLINKocR.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = ds.Tables[ii].Rows[rowcnt][8].ToString();
                        TampsanpvolBVTLINKocR.Attributes.Append(attributeprkwh1);
                        tamprtcBVTLINKoc.AppendChild(TampsanpvolBVTLINKocR);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P2-1-1-1-0";
                        TampsanpcurrBVTLINKoc.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "A";
                        TampsanpcurrBVTLINKoc.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = ds.Tables[ii].Rows[rowcnt][5].ToString();
                        TampsanpcurrBVTLINKoc.Attributes.Append(attributeprkwh1);
                        tamprtcBVTLINKoc.AppendChild(TampsanpcurrBVTLINKoc);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P2-1-1-1-0";
                        TampsanpcurrBVTLINKocR.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "A";
                        TampsanpcurrBVTLINKocR.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = ds.Tables[ii].Rows[rowcnt][9].ToString();
                        TampsanpcurrBVTLINKocR.Attributes.Append(attributeprkwh1);
                        tamprtcBVTLINKoc.AppendChild(TampsanpcurrBVTLINKocR);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P7-1-13-2-0";
                        TampsanpkwhBVTLINKoc.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "k";
                        TampsanpkwhBVTLINKoc.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = ds.Tables[ii].Rows[rowcnt][3].ToString();
                        TampsanpkwhBVTLINKoc.Attributes.Append(attributeprkwh1);
                        tamprtcBVTLINKoc.AppendChild(TampsanpkwhBVTLINKoc);
                    }
                    if (ds.Tables[ii].Rows[rowcnt][0].ToString() == "B-Phase-VT Link Missing" && ds.Tables[ii].Rows[rowcnt][1].ToString() == "Restoration")
                    {
                        attributert = xml_doc.CreateAttribute("CODE");
                        attributert.Value = ds.Tables[ii].Rows[rowcnt][6].ToString();
                        tamprtcBVTLINKre.Attributes.Append(attributert);
                        attributeprkwh1 = xml_doc.CreateAttribute("STATUS");
                        attributeprkwh1.Value = "1";
                        tamprtcBVTLINKre.Attributes.Append(attributeprkwh1);
                        attribute1rt = xml_doc.CreateAttribute("TIME");
                        attribute1rt.Value = ds.Tables[ii].Rows[rowcnt][2].ToString();
                        tamprtcBVTLINKre.Attributes.Append(attribute1rt);
                        tampevent.AppendChild(tamprtcBVTLINKre);

                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P1-1-1-1-0";
                        TampsanpvolBVTLINKre.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "V";
                        TampsanpvolBVTLINKre.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = ds.Tables[ii].Rows[rowcnt][4].ToString();
                        TampsanpvolBVTLINKre.Attributes.Append(attributeprkwh1);
                        tamprtcBVTLINKre.AppendChild(TampsanpvolBVTLINKre);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P1-1-1-1-0";
                        TampsanpvolBVTLINKreR.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "Vr";
                        TampsanpvolBVTLINKreR.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = ds.Tables[ii].Rows[rowcnt][8].ToString();
                        TampsanpvolBVTLINKreR.Attributes.Append(attributeprkwh1);
                        tamprtcBVTLINKre.AppendChild(TampsanpvolBVTLINKreR);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P2-1-1-1-0";
                        TampsanpcurrBVTLINKre.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "A";
                        TampsanpcurrBVTLINKre.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = ds.Tables[ii].Rows[rowcnt][5].ToString();
                        TampsanpcurrBVTLINKre.Attributes.Append(attributeprkwh1);
                        tamprtcBVTLINKre.AppendChild(TampsanpcurrBVTLINKre);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P2-1-1-1-0";
                        TampsanpcurrBVTLINKreR.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "A";
                        TampsanpcurrBVTLINKreR.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = ds.Tables[ii].Rows[rowcnt][9].ToString();
                        TampsanpcurrBVTLINKreR.Attributes.Append(attributeprkwh1);
                        tamprtcBVTLINKre.AppendChild(TampsanpcurrBVTLINKreR);
                        ///
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P7-1-13-2-0";
                        TampsanpkwhBVTLINKre.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "k";
                        TampsanpkwhBVTLINKre.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = ds.Tables[ii].Rows[rowcnt][3].ToString();
                        TampsanpkwhBVTLINKre.Attributes.Append(attributeprkwh1);
                        tamprtcBVTLINKre.AppendChild(TampsanpkwhBVTLINKre);
                    }
                    if (ds.Tables[ii].Rows[rowcnt][0].ToString() == "Y-Phase-VT Link Missing" && ds.Tables[ii].Rows[rowcnt][1].ToString() == "Occurrence")
                    {
                        attributert = xml_doc.CreateAttribute("CODE");
                        attributert.Value = ds.Tables[ii].Rows[rowcnt][6].ToString();
                        tamprtcYVTLINKoc.Attributes.Append(attributert);
                        attributeprkwh1 = xml_doc.CreateAttribute("STATUS");
                        attributeprkwh1.Value = "0";
                        tamprtcYVTLINKoc.Attributes.Append(attributeprkwh1);
                        attribute1rt = xml_doc.CreateAttribute("TIME");
                        attribute1rt.Value = ds.Tables[ii].Rows[rowcnt][2].ToString();
                        tamprtcYVTLINKoc.Attributes.Append(attribute1rt);
                        tampevent.AppendChild(tamprtcYVTLINKoc);

                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P1-1-1-1-0";
                        TampsanpvolYVTLINKoc.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "V";
                        TampsanpvolYVTLINKoc.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = ds.Tables[ii].Rows[rowcnt][4].ToString();
                        TampsanpvolYVTLINKoc.Attributes.Append(attributeprkwh1);
                        tamprtcYVTLINKoc.AppendChild(TampsanpvolYVTLINKoc);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P1-1-1-1-0";
                        TampsanpvolYVTLINKocR.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "Vr";
                        TampsanpvolYVTLINKocR.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = ds.Tables[ii].Rows[rowcnt][8].ToString();
                        TampsanpvolYVTLINKocR.Attributes.Append(attributeprkwh1);
                        tamprtcYVTLINKoc.AppendChild(TampsanpvolYVTLINKocR);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P2-1-1-1-0";
                        TampsanpcurrYVTLINKoc.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "A";
                        TampsanpcurrYVTLINKoc.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = ds.Tables[ii].Rows[rowcnt][5].ToString();
                        TampsanpcurrYVTLINKoc.Attributes.Append(attributeprkwh1);
                        tamprtcYVTLINKoc.AppendChild(TampsanpcurrYVTLINKoc);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P2-1-1-1-0";
                        TampsanpcurrYVTLINKocR.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "A";
                        TampsanpcurrYVTLINKocR.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = ds.Tables[ii].Rows[rowcnt][9].ToString();
                        TampsanpcurrYVTLINKocR.Attributes.Append(attributeprkwh1);
                        tamprtcYVTLINKoc.AppendChild(TampsanpcurrYVTLINKocR);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P7-1-13-2-0";
                        TampsanpkwhYVTLINKoc.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "k";
                        TampsanpkwhYVTLINKoc.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = ds.Tables[ii].Rows[rowcnt][3].ToString();
                        TampsanpkwhYVTLINKoc.Attributes.Append(attributeprkwh1);
                        tamprtcYVTLINKoc.AppendChild(TampsanpkwhYVTLINKoc);
                    }
                    if (ds.Tables[ii].Rows[rowcnt][0].ToString() == "Y-Phase-VT Link Missing" && ds.Tables[ii].Rows[rowcnt][1].ToString() == "Restoration")
                    {
                        attributert = xml_doc.CreateAttribute("CODE");
                        attributert.Value = ds.Tables[ii].Rows[rowcnt][6].ToString();
                        tamprtcYVTLINKre.Attributes.Append(attributert);
                        attributeprkwh1 = xml_doc.CreateAttribute("STATUS");
                        attributeprkwh1.Value = "1";
                        tamprtcYVTLINKre.Attributes.Append(attributeprkwh1);
                        attribute1rt = xml_doc.CreateAttribute("TIME");
                        attribute1rt.Value = ds.Tables[ii].Rows[rowcnt][2].ToString();
                        tamprtcYVTLINKre.Attributes.Append(attribute1rt);
                        tampevent.AppendChild(tamprtcYVTLINKre);

                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P1-1-1-1-0";
                        TampsanpvolYVTLINKre.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "V";
                        TampsanpvolYVTLINKre.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = ds.Tables[ii].Rows[rowcnt][4].ToString();
                        TampsanpvolYVTLINKre.Attributes.Append(attributeprkwh1);
                        tamprtcYVTLINKre.AppendChild(TampsanpvolYVTLINKre);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P1-1-1-1-0";
                        TampsanpvolYVTLINKreR.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "Vr";
                        TampsanpvolYVTLINKreR.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = ds.Tables[ii].Rows[rowcnt][8].ToString();
                        TampsanpvolYVTLINKreR.Attributes.Append(attributeprkwh1);
                        tamprtcYVTLINKre.AppendChild(TampsanpvolYVTLINKreR);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P2-1-1-1-0";
                        TampsanpcurrYVTLINKre.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "A";
                        TampsanpcurrYVTLINKre.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = ds.Tables[ii].Rows[rowcnt][5].ToString();
                        TampsanpcurrYVTLINKre.Attributes.Append(attributeprkwh1);
                        tamprtcYVTLINKre.AppendChild(TampsanpcurrYVTLINKre);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P2-1-1-1-0";
                        TampsanpcurrYVTLINKreR.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "A";
                        TampsanpcurrYVTLINKreR.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = ds.Tables[ii].Rows[rowcnt][9].ToString();
                        TampsanpcurrYVTLINKreR.Attributes.Append(attributeprkwh1);
                        tamprtcYVTLINKre.AppendChild(TampsanpcurrYVTLINKreR);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P7-1-13-2-0";
                        TampsanpkwhYVTLINKre.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "k";
                        TampsanpkwhYVTLINKre.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = ds.Tables[ii].Rows[rowcnt][3].ToString();
                        TampsanpkwhYVTLINKre.Attributes.Append(attributeprkwh1);
                        tamprtcYVTLINKre.AppendChild(TampsanpkwhYVTLINKre);
                    }
                    if (ds.Tables[ii].Rows[rowcnt][0].ToString() == "R-Phase-VT Link Missing" && ds.Tables[ii].Rows[rowcnt][1].ToString() == "Occurrence")
                    {
                        attributert = xml_doc.CreateAttribute("CODE");
                        attributert.Value = ds.Tables[ii].Rows[rowcnt][6].ToString();
                        tamprtcRVTLINKoc.Attributes.Append(attributert);
                        attributeprkwh1 = xml_doc.CreateAttribute("STATUS");
                        attributeprkwh1.Value = "0";
                        tamprtcRVTLINKoc.Attributes.Append(attributeprkwh1);
                        attribute1rt = xml_doc.CreateAttribute("TIME");
                        attribute1rt.Value = ds.Tables[ii].Rows[rowcnt][2].ToString();
                        tamprtcRVTLINKoc.Attributes.Append(attribute1rt);
                        tampevent.AppendChild(tamprtcRVTLINKoc);

                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P1-1-1-1-0";
                        TampsanpvolRVTLINKoc.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "V";
                        TampsanpvolRVTLINKoc.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = ds.Tables[ii].Rows[rowcnt][4].ToString();
                        TampsanpvolRVTLINKoc.Attributes.Append(attributeprkwh1);
                        tamprtcRVTLINKoc.AppendChild(TampsanpvolRVTLINKoc);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P1-1-1-1-0";
                        TampsanpvolRVTLINKocR.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "Vr";
                        TampsanpvolRVTLINKocR.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = ds.Tables[ii].Rows[rowcnt][8].ToString();
                        TampsanpvolRVTLINKocR.Attributes.Append(attributeprkwh1);
                        tamprtcRVTLINKoc.AppendChild(TampsanpvolRVTLINKocR);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P2-1-1-1-0";
                        TampsanpcurrRVTLINKoc.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "A";
                        TampsanpcurrRVTLINKoc.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = ds.Tables[ii].Rows[rowcnt][5].ToString();
                        TampsanpcurrRVTLINKoc.Attributes.Append(attributeprkwh1);
                        tamprtcRVTLINKoc.AppendChild(TampsanpcurrRVTLINKoc);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P2-1-1-1-0";
                        TampsanpcurrRVTLINKocR.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "A";
                        TampsanpcurrRVTLINKocR.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = ds.Tables[ii].Rows[rowcnt][9].ToString();
                        TampsanpcurrRVTLINKocR.Attributes.Append(attributeprkwh1);
                        tamprtcRVTLINKoc.AppendChild(TampsanpcurrRVTLINKocR);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P7-1-13-2-0";
                        TampsanpkwhRVTLINKoc.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "k";
                        TampsanpkwhRVTLINKoc.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = ds.Tables[ii].Rows[rowcnt][3].ToString();
                        TampsanpkwhRVTLINKoc.Attributes.Append(attributeprkwh1);
                        tamprtcRVTLINKoc.AppendChild(TampsanpkwhRVTLINKoc);
                    }
                    if (ds.Tables[ii].Rows[rowcnt][0].ToString() == "R-Phase-VT Link Missing" && ds.Tables[ii].Rows[rowcnt][1].ToString() == "Restoration")
                    {
                        attributert = xml_doc.CreateAttribute("CODE");
                        attributert.Value = ds.Tables[ii].Rows[rowcnt][6].ToString();
                        tamprtcRVTLINKre.Attributes.Append(attributert);
                        attributeprkwh1 = xml_doc.CreateAttribute("STATUS");
                        attributeprkwh1.Value = "1";
                        tamprtcRVTLINKre.Attributes.Append(attributeprkwh1);
                        attribute1rt = xml_doc.CreateAttribute("TIME");
                        attribute1rt.Value = ds.Tables[ii].Rows[rowcnt][2].ToString();
                        tamprtcRVTLINKre.Attributes.Append(attribute1rt);
                        tampevent.AppendChild(tamprtcRVTLINKre);

                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P1-1-1-1-0";
                        TampsanpvolRVTLINKre.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "V";
                        TampsanpvolRVTLINKre.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = ds.Tables[ii].Rows[rowcnt][4].ToString();
                        TampsanpvolRVTLINKre.Attributes.Append(attributeprkwh1);
                        tamprtcRVTLINKre.AppendChild(TampsanpvolRVTLINKre);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P1-1-1-1-0";
                        TampsanpvolRVTLINKreR.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "Vr";
                        TampsanpvolRVTLINKreR.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = ds.Tables[ii].Rows[rowcnt][8].ToString();
                        TampsanpvolRVTLINKreR.Attributes.Append(attributeprkwh1);
                        tamprtcRVTLINKre.AppendChild(TampsanpvolRVTLINKreR);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P2-1-1-1-0";
                        TampsanpcurrRVTLINKre.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "A";
                        TampsanpcurrRVTLINKre.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = ds.Tables[ii].Rows[rowcnt][5].ToString();
                        TampsanpcurrRVTLINKre.Attributes.Append(attributeprkwh1);
                        tamprtcRVTLINKre.AppendChild(TampsanpcurrRVTLINKre);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P2-1-1-1-0";
                        TampsanpcurrRVTLINKreR.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "A";
                        TampsanpcurrRVTLINKreR.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = ds.Tables[ii].Rows[rowcnt][9].ToString();
                        TampsanpcurrRVTLINKreR.Attributes.Append(attributeprkwh1);
                        tamprtcRVTLINKre.AppendChild(TampsanpcurrRVTLINKreR);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P7-1-13-2-0";
                        TampsanpkwhRVTLINKre.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "k";
                        TampsanpkwhRVTLINKre.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = ds.Tables[ii].Rows[rowcnt][3].ToString();
                        TampsanpkwhRVTLINKre.Attributes.Append(attributeprkwh1);
                        tamprtcRVTLINKre.AppendChild(TampsanpkwhRVTLINKre);
                    }
                    if (ds.Tables[ii].Rows[rowcnt][0].ToString() == "Earth" && ds.Tables[ii].Rows[rowcnt][1].ToString() == "Occurrence")
                    {
                        attributert = xml_doc.CreateAttribute("CODE");
                        attributert.Value = ds.Tables[ii].Rows[rowcnt][6].ToString();
                        tamprtcearthoc.Attributes.Append(attributert);
                        attributeprkwh1 = xml_doc.CreateAttribute("STATUS");
                        attributeprkwh1.Value = "0";
                        tamprtcearthoc.Attributes.Append(attributeprkwh1);
                        attribute1rt = xml_doc.CreateAttribute("TIME");
                        attribute1rt.Value = ds.Tables[ii].Rows[rowcnt][2].ToString();
                        tamprtcearthoc.Attributes.Append(attribute1rt);
                        tampevent.AppendChild(tamprtcearthoc);

                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P1-1-1-1-0";
                        Tampsanpvolearthoc.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "V";
                        Tampsanpvolearthoc.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = ds.Tables[ii].Rows[rowcnt][4].ToString();
                        Tampsanpvolearthoc.Attributes.Append(attributeprkwh1);
                        tamprtcearthoc.AppendChild(Tampsanpvolearthoc);

                        //r///
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P1-1-1-1-0";
                        TampsanpvolearthocR.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "Vr";
                        TampsanpvolearthocR.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = ds.Tables[ii].Rows[rowcnt][8].ToString();
                        TampsanpvolearthocR.Attributes.Append(attributeprkwh1);
                        tamprtcearthoc.AppendChild(TampsanpvolearthocR);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P2-1-1-1-0";
                        Tampsanpcurrearthoc.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "A";
                        Tampsanpcurrearthoc.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = ds.Tables[ii].Rows[rowcnt][5].ToString();
                        Tampsanpcurrearthoc.Attributes.Append(attributeprkwh1);
                        tamprtcearthoc.AppendChild(Tampsanpcurrearthoc);
                        //r//
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P2-1-1-1-0";
                        TampsanpcurrearthocR.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "A";
                        TampsanpcurrearthocR.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = ds.Tables[ii].Rows[rowcnt][9].ToString();
                        TampsanpcurrearthocR.Attributes.Append(attributeprkwh1);
                        tamprtcearthoc.AppendChild(TampsanpcurrearthocR);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P7-1-13-2-0";
                        Tampsanpkwhearthoc.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "k";
                        Tampsanpkwhearthoc.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = ds.Tables[ii].Rows[rowcnt][3].ToString();
                        Tampsanpkwhearthoc.Attributes.Append(attributeprkwh1);
                        tamprtcearthoc.AppendChild(Tampsanpkwhearthoc);
                    }
                    if (ds.Tables[ii].Rows[rowcnt][0].ToString() == "Earth" && ds.Tables[ii].Rows[rowcnt][1].ToString() == "Restoration")
                    {
                        attributert = xml_doc.CreateAttribute("CODE");
                        attributert.Value = ds.Tables[ii].Rows[rowcnt][6].ToString();
                        tamprtcearthre.Attributes.Append(attributert);
                        attributeprkwh1 = xml_doc.CreateAttribute("STATUS");
                        attributeprkwh1.Value = "1";
                        tamprtcearthre.Attributes.Append(attributeprkwh1);
                        attribute1rt = xml_doc.CreateAttribute("TIME");
                        attribute1rt.Value = ds.Tables[ii].Rows[rowcnt][2].ToString();
                        tamprtcearthre.Attributes.Append(attribute1rt);
                        tampevent.AppendChild(tamprtcearthre);

                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P1-1-1-1-0";
                        Tampsanpvolearthre.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "V";
                        Tampsanpvolearthre.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = ds.Tables[ii].Rows[rowcnt][4].ToString();
                        Tampsanpvolearthre.Attributes.Append(attributeprkwh1);
                        tamprtcearthre.AppendChild(Tampsanpvolearthre);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P1-1-1-1-0";
                        TampsanpvolearthreR.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "Vr";
                        TampsanpvolearthreR.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = ds.Tables[ii].Rows[rowcnt][8].ToString();
                        TampsanpvolearthreR.Attributes.Append(attributeprkwh1);
                        tamprtcearthre.AppendChild(TampsanpvolearthreR);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P2-1-1-1-0";
                        Tampsanpcurrearthre.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "A";
                        Tampsanpcurrearthre.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = ds.Tables[ii].Rows[rowcnt][5].ToString();
                        Tampsanpcurrearthre.Attributes.Append(attributeprkwh1);
                        tamprtcearthre.AppendChild(Tampsanpcurrearthre);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P2-1-1-1-0";
                        TampsanpcurrearthreR.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "A";
                        TampsanpcurrearthreR.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = ds.Tables[ii].Rows[rowcnt][9].ToString();
                        TampsanpcurrearthreR.Attributes.Append(attributeprkwh1);
                        tamprtcearthre.AppendChild(TampsanpcurrearthreR);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P7-1-13-2-0";
                        Tampsanpkwhearthre.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "k";
                        Tampsanpkwhearthre.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = ds.Tables[ii].Rows[rowcnt][3].ToString();
                        Tampsanpkwhearthre.Attributes.Append(attributeprkwh1);
                        tamprtcearthre.AppendChild(Tampsanpkwhearthre);
                    }
                    if (ds.Tables[ii].Rows[rowcnt][0].ToString() == "Magnet" && ds.Tables[ii].Rows[rowcnt][1].ToString() == "Occurrence")
                    {
                        attributert = xml_doc.CreateAttribute("CODE");
                        attributert.Value = ds.Tables[ii].Rows[rowcnt][6].ToString();
                        tamprtcmagoc.Attributes.Append(attributert);
                        attributeprkwh1 = xml_doc.CreateAttribute("STATUS");
                        attributeprkwh1.Value = "0";
                        tamprtcmagoc.Attributes.Append(attributeprkwh1);
                        attribute1rt = xml_doc.CreateAttribute("TIME");
                        attribute1rt.Value = ds.Tables[ii].Rows[rowcnt][2].ToString();
                        tamprtcmagoc.Attributes.Append(attribute1rt);
                        tampevent.AppendChild(tamprtcmagoc);

                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P1-1-1-1-0";
                        Tampsanpvolmagoc.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "V";
                        Tampsanpvolmagoc.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = ds.Tables[ii].Rows[rowcnt][4].ToString();
                        Tampsanpvolmagoc.Attributes.Append(attributeprkwh1);
                        tamprtcmagoc.AppendChild(Tampsanpvolmagoc);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P1-1-1-1-0";
                        TampsanpvolmagocR.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "Vr";
                        TampsanpvolmagocR.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = ds.Tables[ii].Rows[rowcnt][8].ToString();
                        TampsanpvolmagocR.Attributes.Append(attributeprkwh1);
                        tamprtcmagoc.AppendChild(TampsanpvolmagocR);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P2-1-1-1-0";
                        Tampsanpcurrmagoc.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "A";
                        Tampsanpcurrmagoc.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = ds.Tables[ii].Rows[rowcnt][5].ToString();
                        Tampsanpcurrmagoc.Attributes.Append(attributeprkwh1);
                        tamprtcmagoc.AppendChild(Tampsanpcurrmagoc);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P2-1-1-1-0";
                        TampsanpcurrmagocR.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "A";
                        TampsanpcurrmagocR.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = ds.Tables[ii].Rows[rowcnt][9].ToString();
                        TampsanpcurrmagocR.Attributes.Append(attributeprkwh1);
                        tamprtcmagoc.AppendChild(TampsanpcurrmagocR);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P7-1-13-2-0";
                        Tampsanpkwhmagoc.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "k";
                        Tampsanpkwhmagoc.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = ds.Tables[ii].Rows[rowcnt][3].ToString();
                        Tampsanpkwhmagoc.Attributes.Append(attributeprkwh1);
                        tamprtcmagoc.AppendChild(Tampsanpkwhmagoc);
                    }
                    if (ds.Tables[ii].Rows[rowcnt][0].ToString() == "Magnet" && ds.Tables[ii].Rows[rowcnt][1].ToString() == "Restoration")
                    {
                        attributert = xml_doc.CreateAttribute("CODE");
                        attributert.Value = ds.Tables[ii].Rows[rowcnt][6].ToString();
                        tamprtcmagre.Attributes.Append(attributert);
                        attributeprkwh1 = xml_doc.CreateAttribute("STATUS");
                        attributeprkwh1.Value = "1";
                        tamprtcmagre.Attributes.Append(attributeprkwh1);
                        attribute1rt = xml_doc.CreateAttribute("TIME");
                        attribute1rt.Value = ds.Tables[ii].Rows[rowcnt][2].ToString();
                        tamprtcmagre.Attributes.Append(attribute1rt);
                        tampevent.AppendChild(tamprtcmagre);

                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P1-1-1-1-0";
                        Tampsanpvolmagre.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "V";
                        Tampsanpvolmagre.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = ds.Tables[ii].Rows[rowcnt][4].ToString();
                        Tampsanpvolmagre.Attributes.Append(attributeprkwh1);
                        tamprtcmagre.AppendChild(Tampsanpvolmagre);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P1-1-1-1-0";
                        TampsanpvolmagreR.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "Vr";
                        TampsanpvolmagreR.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = ds.Tables[ii].Rows[rowcnt][8].ToString();
                        TampsanpvolmagreR.Attributes.Append(attributeprkwh1);
                        tamprtcmagre.AppendChild(TampsanpvolmagreR);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P2-1-1-1-0";
                        Tampsanpcurrmagre.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "A";
                        Tampsanpcurrmagre.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = ds.Tables[ii].Rows[rowcnt][5].ToString();
                        Tampsanpcurrmagre.Attributes.Append(attributeprkwh1);
                        tamprtcmagre.AppendChild(Tampsanpcurrmagre);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P2-1-1-1-0";
                        TampsanpcurrmagreR.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "A";
                        TampsanpcurrmagreR.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = ds.Tables[ii].Rows[rowcnt][9].ToString();
                        TampsanpcurrmagreR.Attributes.Append(attributeprkwh1);
                        tamprtcmagre.AppendChild(TampsanpcurrmagreR);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P7-1-13-2-0";
                        Tampsanpkwhmagre.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "k";
                        Tampsanpkwhmagre.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = ds.Tables[ii].Rows[rowcnt][3].ToString();
                        Tampsanpkwhmagre.Attributes.Append(attributeprkwh1);
                        tamprtcmagre.AppendChild(Tampsanpkwhmagre);
                    }
                    if (ds.Tables[ii].Rows[rowcnt][0].ToString() == "Phase-R CT Reverse" && ds.Tables[ii].Rows[rowcnt][1].ToString() == "Occurrence")
                    {
                        attributert = xml_doc.CreateAttribute("CODE");
                        attributert.Value = ds.Tables[ii].Rows[rowcnt][6].ToString();
                        tamprtcRCTREVoc.Attributes.Append(attributert);
                        attributeprkwh1 = xml_doc.CreateAttribute("STATUS");
                        attributeprkwh1.Value = "0";
                        tamprtcRCTREVoc.Attributes.Append(attributeprkwh1);
                        attribute1rt = xml_doc.CreateAttribute("TIME");
                        attribute1rt.Value = ds.Tables[ii].Rows[rowcnt][2].ToString();
                        tamprtcRCTREVoc.Attributes.Append(attribute1rt);
                        tampevent.AppendChild(tamprtcRCTREVoc);

                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P1-1-1-1-0";
                        TampsanpvolRCTREVoc.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "V";
                        TampsanpvolRCTREVoc.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = ds.Tables[ii].Rows[rowcnt][4].ToString();
                        TampsanpvolRCTREVoc.Attributes.Append(attributeprkwh1);
                        tamprtcRCTREVoc.AppendChild(TampsanpvolRCTREVoc);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P1-1-1-1-0";
                        TampsanpvolRCTREVocR.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "Vr";
                        TampsanpvolRCTREVocR.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = ds.Tables[ii].Rows[rowcnt][8].ToString();
                        TampsanpvolRCTREVocR.Attributes.Append(attributeprkwh1);
                        tamprtcRCTREVoc.AppendChild(TampsanpvolRCTREVocR);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P2-1-1-1-0";
                        TampsanpcurrRCTREVoc.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "A";
                        TampsanpcurrRCTREVoc.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = ds.Tables[ii].Rows[rowcnt][5].ToString();
                        TampsanpcurrRCTREVoc.Attributes.Append(attributeprkwh1);
                        tamprtcRCTREVoc.AppendChild(TampsanpcurrRCTREVoc);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P2-1-1-1-0";
                        TampsanpcurrRCTREVocR.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "A";
                        TampsanpcurrRCTREVocR.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = ds.Tables[ii].Rows[rowcnt][9].ToString();
                        TampsanpcurrRCTREVocR.Attributes.Append(attributeprkwh1);
                        tamprtcRCTREVoc.AppendChild(TampsanpcurrRCTREVocR);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P7-1-13-2-0";
                        TampsanpkwhRCTREVoc.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "k";
                        TampsanpkwhRCTREVoc.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = ds.Tables[ii].Rows[rowcnt][3].ToString();
                        TampsanpkwhRCTREVoc.Attributes.Append(attributeprkwh1);
                        tamprtcRCTREVoc.AppendChild(TampsanpkwhRCTREVoc);
                    }
                    if (ds.Tables[ii].Rows[rowcnt][0].ToString() == "Phase-R CT Reverse" && ds.Tables[ii].Rows[rowcnt][1].ToString() == "Restoration")
                    {
                        attributert = xml_doc.CreateAttribute("CODE");
                        attributert.Value = ds.Tables[ii].Rows[rowcnt][6].ToString();
                        // tamprtcrevre.Attributes.Append(attributert);
                        tamprtcRCTREVre.Attributes.Append(attributert);
                        attributeprkwh1 = xml_doc.CreateAttribute("STATUS");
                        attributeprkwh1.Value = "1";
                        // tamprtcrevre.Attributes.Append(attributeprkwh1);
                        tamprtcRCTREVre.Attributes.Append(attributeprkwh1);
                        attribute1rt = xml_doc.CreateAttribute("TIME");
                        attribute1rt.Value = ds.Tables[ii].Rows[rowcnt][2].ToString();
                        // tamprtcrevre.Attributes.Append(attribute1rt);
                        tamprtcRCTREVre.Attributes.Append(attribute1rt);
                        // tampevent.AppendChild(tamprtcrevre);
                        tampevent.AppendChild(tamprtcRCTREVre);


                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P1-1-1-1-0";
                        TampsanpvolRCTREVre.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "V";
                        TampsanpvolRCTREVre.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = ds.Tables[ii].Rows[rowcnt][4].ToString();
                        TampsanpvolRCTREVre.Attributes.Append(attributeprkwh1);
                        tamprtcRCTREVre.AppendChild(TampsanpvolRCTREVre);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P1-1-1-1-0";
                        TampsanpvolRCTREVreR.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "Vr";
                        TampsanpvolRCTREVreR.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = ds.Tables[ii].Rows[rowcnt][8].ToString();
                        TampsanpvolRCTREVreR.Attributes.Append(attributeprkwh1);
                        tamprtcRCTREVre.AppendChild(TampsanpvolRCTREVreR);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P2-1-1-1-0";
                        TampsanpcurrRCTREVre.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "A";
                        TampsanpcurrRCTREVre.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = ds.Tables[ii].Rows[rowcnt][5].ToString();
                        TampsanpcurrRCTREVre.Attributes.Append(attributeprkwh1);
                        tamprtcRCTREVre.AppendChild(TampsanpcurrRCTREVre);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P2-1-1-1-0";
                        TampsanpcurrRCTREVreR.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "A";
                        TampsanpcurrRCTREVreR.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = ds.Tables[ii].Rows[rowcnt][9].ToString();
                        TampsanpcurrRCTREVreR.Attributes.Append(attributeprkwh1);
                        tamprtcRCTREVre.AppendChild(TampsanpcurrRCTREVreR);
                        //

                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P7-1-13-2-0";
                        TampsanpkwhRCTREVre.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "k";
                        TampsanpkwhRCTREVre.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = ds.Tables[ii].Rows[rowcnt][3].ToString();
                        TampsanpkwhRCTREVre.Attributes.Append(attributeprkwh1);
                        tamprtcRCTREVre.AppendChild(TampsanpkwhRCTREVre);
                    }/////////////
                    if (ds.Tables[ii].Rows[rowcnt][0].ToString() == "Phase-Y CT Reverse" && ds.Tables[ii].Rows[rowcnt][1].ToString() == "Occurrence")
                    {
                        attributert = xml_doc.CreateAttribute("CODE");
                        attributert.Value = ds.Tables[ii].Rows[rowcnt][6].ToString();
                        tamprtcYCTREVoc.Attributes.Append(attributert);
                        attributeprkwh1 = xml_doc.CreateAttribute("STATUS");
                        attributeprkwh1.Value = "0";
                        tamprtcYCTREVoc.Attributes.Append(attributeprkwh1);
                        attribute1rt = xml_doc.CreateAttribute("TIME");
                        attribute1rt.Value = ds.Tables[ii].Rows[rowcnt][2].ToString();
                        tamprtcYCTREVoc.Attributes.Append(attribute1rt);
                        tampevent.AppendChild(tamprtcYCTREVoc);

                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P1-1-1-1-0";
                        TampsanpvolYCTREVoc.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "V";
                        TampsanpvolYCTREVoc.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = ds.Tables[ii].Rows[rowcnt][4].ToString();
                        TampsanpvolYCTREVoc.Attributes.Append(attributeprkwh1);
                        tamprtcYCTREVoc.AppendChild(TampsanpvolYCTREVoc);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P1-1-1-1-0";
                        TampsanpvolYCTREVocR.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "Vr";
                        TampsanpvolYCTREVocR.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = ds.Tables[ii].Rows[rowcnt][8].ToString();
                        TampsanpvolYCTREVocR.Attributes.Append(attributeprkwh1);
                        tamprtcYCTREVoc.AppendChild(TampsanpvolYCTREVocR);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P2-1-1-1-0";
                        TampsanpcurrYCTREVoc.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "A";
                        TampsanpcurrYCTREVoc.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = ds.Tables[ii].Rows[rowcnt][5].ToString();
                        TampsanpcurrYCTREVoc.Attributes.Append(attributeprkwh1);
                        tamprtcYCTREVoc.AppendChild(TampsanpcurrYCTREVoc);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P2-1-1-1-0";
                        TampsanpcurrYCTREVocR.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "A";
                        TampsanpcurrYCTREVocR.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = ds.Tables[ii].Rows[rowcnt][9].ToString();
                        TampsanpcurrYCTREVocR.Attributes.Append(attributeprkwh1);
                        tamprtcYCTREVoc.AppendChild(TampsanpcurrYCTREVocR);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P7-1-13-2-0";
                        TampsanpkwhYCTREVoc.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "k";
                        TampsanpkwhYCTREVoc.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = ds.Tables[ii].Rows[rowcnt][3].ToString();
                        TampsanpkwhYCTREVoc.Attributes.Append(attributeprkwh1);
                        tamprtcYCTREVoc.AppendChild(TampsanpkwhYCTREVoc);
                    }
                    if (ds.Tables[ii].Rows[rowcnt][0].ToString() == "Phase-Y CT Reverse" && ds.Tables[ii].Rows[rowcnt][1].ToString() == "Restoration")
                    {
                        attributert = xml_doc.CreateAttribute("CODE");
                        attributert.Value = ds.Tables[ii].Rows[rowcnt][6].ToString();
                        tamprtcYCTREVre.Attributes.Append(attributert);
                        attributeprkwh1 = xml_doc.CreateAttribute("STATUS");
                        attributeprkwh1.Value = "1";
                        tamprtcYCTREVre.Attributes.Append(attributeprkwh1);
                        attribute1rt = xml_doc.CreateAttribute("TIME");
                        attribute1rt.Value = ds.Tables[ii].Rows[rowcnt][2].ToString();
                        tamprtcYCTREVre.Attributes.Append(attribute1rt);
                        tampevent.AppendChild(tamprtcYCTREVre);

                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P1-1-1-1-0";
                        TampsanpvolYCTREVre.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "V";
                        TampsanpvolYCTREVre.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = ds.Tables[ii].Rows[rowcnt][4].ToString();
                        TampsanpvolYCTREVre.Attributes.Append(attributeprkwh1);
                        tamprtcYCTREVre.AppendChild(TampsanpvolYCTREVre);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P1-1-1-1-0";
                        TampsanpvolYCTREVreR.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "Vr";
                        TampsanpvolYCTREVreR.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = ds.Tables[ii].Rows[rowcnt][8].ToString();
                        TampsanpvolYCTREVreR.Attributes.Append(attributeprkwh1);
                        tamprtcYCTREVre.AppendChild(TampsanpvolYCTREVreR);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P2-1-1-1-0";
                        TampsanpcurrYCTREVre.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "A";
                        TampsanpcurrYCTREVre.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = ds.Tables[ii].Rows[rowcnt][5].ToString();
                        TampsanpcurrYCTREVre.Attributes.Append(attributeprkwh1);
                        tamprtcYCTREVre.AppendChild(TampsanpcurrYCTREVre);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P2-1-1-1-0";
                        TampsanpcurrYCTREVreR.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "A";
                        TampsanpcurrYCTREVreR.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = ds.Tables[ii].Rows[rowcnt][9].ToString();
                        TampsanpcurrYCTREVreR.Attributes.Append(attributeprkwh1);
                        tamprtcYCTREVre.AppendChild(TampsanpcurrYCTREVreR);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P7-1-13-2-0";
                        TampsanpkwhYCTREVre.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "k";
                        TampsanpkwhYCTREVre.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = ds.Tables[ii].Rows[rowcnt][3].ToString();
                        TampsanpkwhYCTREVre.Attributes.Append(attributeprkwh1);
                        tamprtcYCTREVre.AppendChild(TampsanpkwhYCTREVre);
                    }
                    if (ds.Tables[ii].Rows[rowcnt][0].ToString() == "Phase-B CT Reverse" && ds.Tables[ii].Rows[rowcnt][1].ToString() == "Occurrence")
                    {
                        attributert = xml_doc.CreateAttribute("CODE");
                        attributert.Value = ds.Tables[ii].Rows[rowcnt][6].ToString();
                        tamprtcBCTREVoc.Attributes.Append(attributert);
                        attributeprkwh1 = xml_doc.CreateAttribute("STATUS");
                        attributeprkwh1.Value = "0";
                        tamprtcBCTREVoc.Attributes.Append(attributeprkwh1);
                        attribute1rt = xml_doc.CreateAttribute("TIME");
                        attribute1rt.Value = ds.Tables[ii].Rows[rowcnt][2].ToString();
                        tamprtcBCTREVoc.Attributes.Append(attribute1rt);
                        tampevent.AppendChild(tamprtcBCTREVoc);

                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P1-1-1-1-0";
                        TampsanpvolBCTREVoc.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "V";
                        TampsanpvolBCTREVoc.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = ds.Tables[ii].Rows[rowcnt][4].ToString();
                        TampsanpvolBCTREVoc.Attributes.Append(attributeprkwh1);
                        tamprtcBCTREVoc.AppendChild(TampsanpvolBCTREVoc);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P1-1-1-1-0";
                        TampsanpvolBCTREVocR.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "Vr";
                        TampsanpvolBCTREVocR.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = ds.Tables[ii].Rows[rowcnt][8].ToString();
                        TampsanpvolBCTREVocR.Attributes.Append(attributeprkwh1);
                        tamprtcBCTREVoc.AppendChild(TampsanpvolBCTREVocR);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P2-1-1-1-0";
                        TampsanpcurrBCTREVoc.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "A";
                        TampsanpcurrBCTREVoc.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = ds.Tables[ii].Rows[rowcnt][5].ToString();
                        TampsanpcurrBCTREVoc.Attributes.Append(attributeprkwh1);
                        tamprtcBCTREVoc.AppendChild(TampsanpcurrBCTREVoc);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P2-1-1-1-0";
                        TampsanpcurrBCTREVocR.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "A";
                        TampsanpcurrBCTREVocR.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = ds.Tables[ii].Rows[rowcnt][9].ToString();
                        TampsanpcurrBCTREVocR.Attributes.Append(attributeprkwh1);
                        tamprtcBCTREVoc.AppendChild(TampsanpcurrBCTREVocR);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P7-1-13-2-0";
                        TampsanpkwhBCTREVoc.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "k";
                        TampsanpkwhBCTREVoc.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = ds.Tables[ii].Rows[rowcnt][3].ToString();
                        TampsanpkwhBCTREVoc.Attributes.Append(attributeprkwh1);
                        tamprtcBCTREVoc.AppendChild(TampsanpkwhBCTREVoc);
                    }
                    if (ds.Tables[ii].Rows[rowcnt][0].ToString() == "Phase-B CT Reverse" && ds.Tables[ii].Rows[rowcnt][1].ToString() == "Restoration")
                    {
                        attributert = xml_doc.CreateAttribute("CODE");
                        attributert.Value = ds.Tables[ii].Rows[rowcnt][6].ToString();
                        tamprtcBCTREVre.Attributes.Append(attributert);
                        attributeprkwh1 = xml_doc.CreateAttribute("STATUS");
                        attributeprkwh1.Value = "1";
                        tamprtcBCTREVre.Attributes.Append(attributeprkwh1);
                        attribute1rt = xml_doc.CreateAttribute("TIME");
                        attribute1rt.Value = ds.Tables[ii].Rows[rowcnt][2].ToString();
                        tamprtcBCTREVre.Attributes.Append(attribute1rt);
                        tampevent.AppendChild(tamprtcBCTREVre);

                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P1-1-1-1-0";
                        TampsanpvolBCTREVre.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "V";
                        TampsanpvolBCTREVre.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = ds.Tables[ii].Rows[rowcnt][4].ToString();
                        TampsanpvolBCTREVre.Attributes.Append(attributeprkwh1);
                        tamprtcBCTREVre.AppendChild(TampsanpvolBCTREVre);
                        //

                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P1-1-1-1-0";
                        TampsanpvolBCTREVreR.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "Vr";
                        TampsanpvolBCTREVreR.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = ds.Tables[ii].Rows[rowcnt][8].ToString();
                        TampsanpvolBCTREVreR.Attributes.Append(attributeprkwh1);
                        tamprtcBCTREVre.AppendChild(TampsanpvolBCTREVreR);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P2-1-1-1-0";
                        TampsanpcurrBCTREVre.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "A";
                        TampsanpcurrBCTREVre.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = ds.Tables[ii].Rows[rowcnt][5].ToString();
                        TampsanpcurrBCTREVre.Attributes.Append(attributeprkwh1);
                        tamprtcBCTREVre.AppendChild(TampsanpcurrBCTREVre);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P2-1-1-1-0";
                        TampsanpcurrBCTREVreR.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "A";
                        TampsanpcurrBCTREVreR.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = ds.Tables[ii].Rows[rowcnt][9].ToString();
                        TampsanpcurrBCTREVreR.Attributes.Append(attributeprkwh1);
                        tamprtcBCTREVre.AppendChild(TampsanpcurrBCTREVreR);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P7-1-13-2-0";
                        TampsanpkwhBCTREVre.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "k";
                        TampsanpkwhBCTREVre.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = ds.Tables[ii].Rows[rowcnt][3].ToString();
                        TampsanpkwhBCTREVre.Attributes.Append(attributeprkwh1);
                        tamprtcBCTREVre.AppendChild(TampsanpkwhBCTREVre);
                    }
                    if (ds.Tables[ii].Rows[rowcnt][0].ToString() == "Phase-R CT Open" && ds.Tables[ii].Rows[rowcnt][1].ToString() == "Occurrence")
                    {
                        attributert = xml_doc.CreateAttribute("CODE");
                        attributert.Value = ds.Tables[ii].Rows[rowcnt][6].ToString();
                        tamprtcRCTOPoc.Attributes.Append(attributert);
                        attributeprkwh1 = xml_doc.CreateAttribute("STATUS");
                        attributeprkwh1.Value = "0";
                        tamprtcRCTOPoc.Attributes.Append(attributeprkwh1);
                        attribute1rt = xml_doc.CreateAttribute("TIME");
                        attribute1rt.Value = ds.Tables[ii].Rows[rowcnt][2].ToString();
                        tamprtcRCTOPoc.Attributes.Append(attribute1rt);
                        tampevent.AppendChild(tamprtcRCTOPoc);

                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P1-1-1-1-0";
                        TampsanpvolRCTOPoc.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "V";
                        TampsanpvolRCTOPoc.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = ds.Tables[ii].Rows[rowcnt][4].ToString();
                        TampsanpvolRCTOPoc.Attributes.Append(attributeprkwh1);
                        tamprtcRCTOPoc.AppendChild(TampsanpvolRCTOPoc);
                        //

                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P1-1-1-1-0";
                        TampsanpvolRCTOPocR.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "Vr";
                        TampsanpvolRCTOPocR.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = ds.Tables[ii].Rows[rowcnt][8].ToString();
                        TampsanpvolRCTOPocR.Attributes.Append(attributeprkwh1);
                        tamprtcRCTOPoc.AppendChild(TampsanpvolRCTOPocR);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P2-1-1-1-0";
                        TampsanpcurrRCTOPoc.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "A";
                        TampsanpcurrRCTOPoc.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = ds.Tables[ii].Rows[rowcnt][5].ToString();
                        TampsanpcurrRCTOPoc.Attributes.Append(attributeprkwh1);
                        tamprtcRCTOPoc.AppendChild(TampsanpcurrRCTOPoc);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P2-1-1-1-0";
                        TampsanpcurrRCTOPocR.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "A";
                        TampsanpcurrRCTOPocR.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = ds.Tables[ii].Rows[rowcnt][9].ToString();
                        TampsanpcurrRCTOPocR.Attributes.Append(attributeprkwh1);
                        tamprtcRCTOPoc.AppendChild(TampsanpcurrRCTOPocR);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P7-1-13-2-0";
                        TampsanpkwhRCTOPoc.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "k";
                        TampsanpkwhRCTOPoc.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = ds.Tables[ii].Rows[rowcnt][3].ToString();
                        TampsanpkwhRCTOPoc.Attributes.Append(attributeprkwh1);
                        tamprtcRCTOPoc.AppendChild(TampsanpkwhRCTOPoc);
                    }
                    if (ds.Tables[ii].Rows[rowcnt][0].ToString() == "Phase-R CT Open" && ds.Tables[ii].Rows[rowcnt][1].ToString() == "Restoration")
                    {
                        attributert = xml_doc.CreateAttribute("CODE");
                        attributert.Value = ds.Tables[ii].Rows[rowcnt][6].ToString();
                        tamprtcRCTOPre.Attributes.Append(attributert);
                        attributeprkwh1 = xml_doc.CreateAttribute("STATUS");
                        attributeprkwh1.Value = "1";
                        tamprtcRCTOPre.Attributes.Append(attributeprkwh1);
                        attribute1rt = xml_doc.CreateAttribute("TIME");
                        attribute1rt.Value = ds.Tables[ii].Rows[rowcnt][2].ToString();
                        tamprtcRCTOPre.Attributes.Append(attribute1rt);
                        tampevent.AppendChild(tamprtcRCTOPre);

                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P1-1-1-1-0";
                        TampsanpvolRCTOPre.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "V";
                        TampsanpvolRCTOPre.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = ds.Tables[ii].Rows[rowcnt][4].ToString();
                        TampsanpvolRCTOPre.Attributes.Append(attributeprkwh1);
                        tamprtcRCTOPre.AppendChild(TampsanpvolRCTOPre);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P1-1-1-1-0";
                        TampsanpvolRCTOPreR.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "Vr";
                        TampsanpvolRCTOPreR.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = ds.Tables[ii].Rows[rowcnt][8].ToString();
                        TampsanpvolRCTOPreR.Attributes.Append(attributeprkwh1);
                        tamprtcRCTOPre.AppendChild(TampsanpvolRCTOPreR);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P2-1-1-1-0";
                        TampsanpcurrRCTOPre.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "A";
                        TampsanpcurrRCTOPre.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = ds.Tables[ii].Rows[rowcnt][5].ToString();
                        TampsanpcurrRCTOPre.Attributes.Append(attributeprkwh1);
                        tamprtcRCTOPre.AppendChild(TampsanpcurrRCTOPre);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P2-1-1-1-0";
                        TampsanpcurrRCTOPreR.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "A";
                        TampsanpcurrRCTOPreR.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = ds.Tables[ii].Rows[rowcnt][9].ToString();
                        TampsanpcurrRCTOPreR.Attributes.Append(attributeprkwh1);
                        tamprtcRCTOPre.AppendChild(TampsanpcurrRCTOPreR);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P7-1-13-2-0";
                        TampsanpkwhRCTOPre.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "k";
                        TampsanpkwhRCTOPre.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = ds.Tables[ii].Rows[rowcnt][3].ToString();
                        TampsanpkwhRCTOPre.Attributes.Append(attributeprkwh1);
                        tamprtcRCTOPre.AppendChild(TampsanpkwhRCTOPre);
                    }
                    if (ds.Tables[ii].Rows[rowcnt][0].ToString() == "Phase-Y CT Open" && ds.Tables[ii].Rows[rowcnt][1].ToString() == "Occurrence")
                    {
                        attributert = xml_doc.CreateAttribute("CODE");
                        attributert.Value = ds.Tables[ii].Rows[rowcnt][6].ToString();
                        tamprtcYCTOPoc.Attributes.Append(attributert);
                        attributeprkwh1 = xml_doc.CreateAttribute("STATUS");
                        attributeprkwh1.Value = "0";
                        tamprtcYCTOPoc.Attributes.Append(attributeprkwh1);
                        attribute1rt = xml_doc.CreateAttribute("TIME");
                        attribute1rt.Value = ds.Tables[ii].Rows[rowcnt][2].ToString();
                        tamprtcYCTOPoc.Attributes.Append(attribute1rt);
                        tampevent.AppendChild(tamprtcYCTOPoc);

                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P1-1-1-1-0";
                        TampsanpvolYCTOPoc.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "V";
                        TampsanpvolYCTOPoc.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = ds.Tables[ii].Rows[rowcnt][4].ToString();
                        TampsanpvolYCTOPoc.Attributes.Append(attributeprkwh1);
                        tamprtcYCTOPoc.AppendChild(TampsanpvolYCTOPoc);
                        //

                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P1-1-1-1-0";
                        TampsanpvolYCTOPocR.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "Vr";
                        TampsanpvolYCTOPocR.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = ds.Tables[ii].Rows[rowcnt][8].ToString();
                        TampsanpvolYCTOPocR.Attributes.Append(attributeprkwh1);
                        tamprtcYCTOPoc.AppendChild(TampsanpvolYCTOPocR);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P2-1-1-1-0";
                        TampsanpcurrYCTOPoc.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "A";
                        TampsanpcurrYCTOPoc.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = ds.Tables[ii].Rows[rowcnt][5].ToString();
                        TampsanpcurrYCTOPoc.Attributes.Append(attributeprkwh1);
                        tamprtcYCTOPoc.AppendChild(TampsanpcurrYCTOPoc);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P2-1-1-1-0";
                        TampsanpcurrYCTOPocR.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "A";
                        TampsanpcurrYCTOPocR.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = ds.Tables[ii].Rows[rowcnt][9].ToString();
                        TampsanpcurrYCTOPocR.Attributes.Append(attributeprkwh1);
                        tamprtcYCTOPoc.AppendChild(TampsanpcurrYCTOPocR);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P7-1-13-2-0";
                        TampsanpkwhYCTOPoc.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "k";
                        TampsanpkwhYCTOPoc.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = ds.Tables[ii].Rows[rowcnt][3].ToString();
                        TampsanpkwhYCTOPoc.Attributes.Append(attributeprkwh1);
                        tamprtcYCTOPoc.AppendChild(TampsanpkwhYCTOPoc);
                    }
                    if (ds.Tables[ii].Rows[rowcnt][0].ToString() == "Phase-Y CT Open" && ds.Tables[ii].Rows[rowcnt][1].ToString() == "Restoration")
                    {
                        attributert = xml_doc.CreateAttribute("CODE");
                        attributert.Value = ds.Tables[ii].Rows[rowcnt][6].ToString();
                        tamprtcYCTOPre.Attributes.Append(attributert);
                        attributeprkwh1 = xml_doc.CreateAttribute("STATUS");
                        attributeprkwh1.Value = "1";
                        tamprtcYCTOPre.Attributes.Append(attributeprkwh1);
                        attribute1rt = xml_doc.CreateAttribute("TIME");
                        attribute1rt.Value = ds.Tables[ii].Rows[rowcnt][2].ToString();
                        tamprtcYCTOPre.Attributes.Append(attribute1rt);
                        tampevent.AppendChild(tamprtcYCTOPre);

                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P1-1-1-1-0";
                        TampsanpvolYCTOPre.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "V";
                        TampsanpvolYCTOPre.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = ds.Tables[ii].Rows[rowcnt][4].ToString();
                        TampsanpvolYCTOPre.Attributes.Append(attributeprkwh1);
                        tamprtcYCTOPre.AppendChild(TampsanpvolYCTOPre);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P1-1-1-1-0";
                        TampsanpvolYCTOPreR.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "Vr";
                        TampsanpvolYCTOPreR.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = ds.Tables[ii].Rows[rowcnt][8].ToString();
                        TampsanpvolYCTOPreR.Attributes.Append(attributeprkwh1);
                        tamprtcYCTOPre.AppendChild(TampsanpvolYCTOPreR);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P2-1-1-1-0";
                        TampsanpcurrYCTOPre.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "A";
                        TampsanpcurrYCTOPre.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = ds.Tables[ii].Rows[rowcnt][5].ToString();
                        TampsanpcurrYCTOPre.Attributes.Append(attributeprkwh1);
                        tamprtcYCTOPre.AppendChild(TampsanpcurrYCTOPre);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P2-1-1-1-0";
                        TampsanpcurrYCTOPreR.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "A";
                        TampsanpcurrYCTOPreR.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = ds.Tables[ii].Rows[rowcnt][9].ToString();
                        TampsanpcurrYCTOPreR.Attributes.Append(attributeprkwh1);
                        tamprtcYCTOPre.AppendChild(TampsanpcurrYCTOPreR);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P7-1-13-0-0";
                        TampsanpkwhYCTOPre.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "k";
                        TampsanpkwhYCTOPre.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = ds.Tables[ii].Rows[rowcnt][3].ToString();
                        TampsanpkwhYCTOPre.Attributes.Append(attributeprkwh1);
                        tamprtcYCTOPre.AppendChild(TampsanpkwhYCTOPre);
                    }
                    if (ds.Tables[ii].Rows[rowcnt][0].ToString() == "Phase-B CT Open" && ds.Tables[ii].Rows[rowcnt][1].ToString() == "Occurrence")
                    {
                        attributert = xml_doc.CreateAttribute("CODE");
                        attributert.Value = ds.Tables[ii].Rows[rowcnt][6].ToString();
                        tamprtcBCTOPoc.Attributes.Append(attributert);
                        attributeprkwh1 = xml_doc.CreateAttribute("STATUS");
                        attributeprkwh1.Value = "0";
                        tamprtcBCTOPoc.Attributes.Append(attributeprkwh1);
                        attribute1rt = xml_doc.CreateAttribute("TIME");
                        attribute1rt.Value = ds.Tables[ii].Rows[rowcnt][2].ToString();
                        tamprtcBCTOPoc.Attributes.Append(attribute1rt);
                        tampevent.AppendChild(tamprtcBCTOPoc);

                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P1-1-1-1-0";
                        TampsanpvolBCTOPoc.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "V";
                        TampsanpvolBCTOPoc.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = ds.Tables[ii].Rows[rowcnt][4].ToString();
                        TampsanpvolBCTOPoc.Attributes.Append(attributeprkwh1);
                        tamprtcBCTOPoc.AppendChild(TampsanpvolBCTOPoc);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P1-1-1-1-0";
                        TampsanpvolBCTOPocR.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "Vr";
                        TampsanpvolBCTOPocR.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = ds.Tables[ii].Rows[rowcnt][8].ToString();
                        TampsanpvolBCTOPocR.Attributes.Append(attributeprkwh1);
                        tamprtcBCTOPoc.AppendChild(TampsanpvolBCTOPocR);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P2-1-1-1-0";
                        TampsanpcurrBCTOPoc.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "A";
                        TampsanpcurrBCTOPoc.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = ds.Tables[ii].Rows[rowcnt][5].ToString();
                        TampsanpcurrBCTOPoc.Attributes.Append(attributeprkwh1);
                        tamprtcBCTOPoc.AppendChild(TampsanpcurrBCTOPoc);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P2-1-1-1-0";
                        TampsanpcurrBCTOPocR.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "A";
                        TampsanpcurrBCTOPocR.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = ds.Tables[ii].Rows[rowcnt][9].ToString();
                        TampsanpcurrBCTOPocR.Attributes.Append(attributeprkwh1);
                        tamprtcBCTOPoc.AppendChild(TampsanpcurrBCTOPocR);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P7-1-13-2-0";
                        TampsanpkwhBCTOPoc.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "k";
                        TampsanpkwhBCTOPoc.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = ds.Tables[ii].Rows[rowcnt][3].ToString();
                        TampsanpkwhBCTOPoc.Attributes.Append(attributeprkwh1);
                        tamprtcBCTOPoc.AppendChild(TampsanpkwhBCTOPoc);
                    }
                    if (ds.Tables[ii].Rows[rowcnt][0].ToString() == "Phase-B CT Open" && ds.Tables[ii].Rows[rowcnt][1].ToString() == "Restoration")
                    {
                        attributert = xml_doc.CreateAttribute("CODE");
                        attributert.Value = ds.Tables[ii].Rows[rowcnt][6].ToString();
                        tamprtcBCTOPre.Attributes.Append(attributert);
                        attributeprkwh1 = xml_doc.CreateAttribute("STATUS");
                        attributeprkwh1.Value = "1";
                        tamprtcBCTOPre.Attributes.Append(attributeprkwh1);
                        attribute1rt = xml_doc.CreateAttribute("TIME");
                        attribute1rt.Value = ds.Tables[ii].Rows[rowcnt][2].ToString();
                        tamprtcBCTOPre.Attributes.Append(attribute1rt);
                        tampevent.AppendChild(tamprtcBCTOPre);

                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P1-1-1-1-0";
                        TampsanpvolBCTOPre.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "V";
                        TampsanpvolBCTOPre.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = ds.Tables[ii].Rows[rowcnt][4].ToString();
                        TampsanpvolBCTOPre.Attributes.Append(attributeprkwh1);
                        tamprtcBCTOPre.AppendChild(TampsanpvolBCTOPre);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P1-1-1-1-0";
                        TampsanpvolBCTOPreR.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "Vr";
                        TampsanpvolBCTOPreR.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = ds.Tables[ii].Rows[rowcnt][8].ToString();
                        TampsanpvolBCTOPreR.Attributes.Append(attributeprkwh1);
                        tamprtcBCTOPre.AppendChild(TampsanpvolBCTOPreR);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P2-1-1-1-0";
                        TampsanpcurrBCTOPre.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "A";
                        TampsanpcurrBCTOPre.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = ds.Tables[ii].Rows[rowcnt][5].ToString();
                        TampsanpcurrBCTOPre.Attributes.Append(attributeprkwh1);
                        tamprtcBCTOPre.AppendChild(TampsanpcurrBCTOPre);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P2-1-1-1-0";
                        TampsanpcurrBCTOPreR.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "A";
                        TampsanpcurrBCTOPreR.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = ds.Tables[ii].Rows[rowcnt][9].ToString();
                        TampsanpcurrBCTOPreR.Attributes.Append(attributeprkwh1);
                        tamprtcBCTOPre.AppendChild(TampsanpcurrBCTOPreR);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P7-1-13-2-0";
                        TampsanpkwhBCTOPre.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "k";
                        TampsanpkwhBCTOPre.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = ds.Tables[ii].Rows[rowcnt][3].ToString();
                        TampsanpkwhBCTOPre.Attributes.Append(attributeprkwh1);
                        tamprtcBCTOPre.AppendChild(TampsanpkwhBCTOPre);
                    }
                    if (ds.Tables[ii].Rows[rowcnt][0].ToString() == "Very Low PF" && ds.Tables[ii].Rows[rowcnt][1].ToString() == "Occurrence")
                    {
                        attributert = xml_doc.CreateAttribute("CODE");
                        attributert.Value = ds.Tables[ii].Rows[rowcnt][6].ToString();
                        tamprtcLPFoc.Attributes.Append(attributert);
                        attributeprkwh1 = xml_doc.CreateAttribute("STATUS");
                        attributeprkwh1.Value = "0";
                        tamprtcLPFoc.Attributes.Append(attributeprkwh1);
                        attribute1rt = xml_doc.CreateAttribute("TIME");
                        attribute1rt.Value = ds.Tables[ii].Rows[rowcnt][2].ToString();
                        tamprtcLPFoc.Attributes.Append(attribute1rt);
                        tampevent.AppendChild(tamprtcLPFoc);

                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P1-1-1-1-0";
                        TampsanpvolLPFoc.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "V";
                        TampsanpvolLPFoc.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = ds.Tables[ii].Rows[rowcnt][4].ToString();
                        TampsanpvolLPFoc.Attributes.Append(attributeprkwh1);
                        tamprtcLPFoc.AppendChild(TampsanpvolLPFoc);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P1-1-1-1-0";
                        TampsanpvolLPFocR.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "Vr";
                        TampsanpvolLPFocR.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = ds.Tables[ii].Rows[rowcnt][8].ToString();
                        TampsanpvolLPFocR.Attributes.Append(attributeprkwh1);
                        tamprtcLPFoc.AppendChild(TampsanpvolLPFocR);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P2-1-1-1-0";
                        TampsanpcurrLPFoc.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "A";
                        TampsanpcurrLPFoc.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = ds.Tables[ii].Rows[rowcnt][5].ToString();
                        TampsanpcurrLPFoc.Attributes.Append(attributeprkwh1);
                        tamprtcLPFoc.AppendChild(TampsanpcurrLPFoc);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P2-1-1-1-0";
                        TampsanpcurrLPFocR.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "A";
                        TampsanpcurrLPFocR.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = ds.Tables[ii].Rows[rowcnt][9].ToString();
                        TampsanpcurrLPFocR.Attributes.Append(attributeprkwh1);
                        tamprtcLPFoc.AppendChild(TampsanpcurrLPFocR);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P7-1-13-2-0";
                        TampsanpkwhLPFoc.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "k";
                        TampsanpkwhLPFoc.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = ds.Tables[ii].Rows[rowcnt][3].ToString();
                        TampsanpkwhLPFoc.Attributes.Append(attributeprkwh1);
                        tamprtcLPFoc.AppendChild(TampsanpkwhLPFoc);
                    }
                    if (ds.Tables[ii].Rows[rowcnt][0].ToString() == "Very Low PF" && ds.Tables[ii].Rows[rowcnt][1].ToString() == "Restoration")
                    {
                        attributert = xml_doc.CreateAttribute("CODE");
                        attributert.Value = ds.Tables[ii].Rows[rowcnt][6].ToString();
                        tamprtcLPFre.Attributes.Append(attributert);
                        attributeprkwh1 = xml_doc.CreateAttribute("STATUS");
                        attributeprkwh1.Value = "1";
                        tamprtcLPFre.Attributes.Append(attributeprkwh1);
                        attribute1rt = xml_doc.CreateAttribute("TIME");
                        attribute1rt.Value = ds.Tables[ii].Rows[rowcnt][2].ToString();
                        tamprtcLPFre.Attributes.Append(attribute1rt);
                        tampevent.AppendChild(tamprtcLPFre);

                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P1-1-1-1-0";
                        TampsanpvolLPFre.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "V";
                        TampsanpvolLPFre.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = ds.Tables[ii].Rows[rowcnt][4].ToString();
                        TampsanpvolLPFre.Attributes.Append(attributeprkwh1);
                        tamprtcLPFre.AppendChild(TampsanpvolLPFre);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P1-1-1-1-0";
                        TampsanpvolLPFreR.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "Vr";
                        TampsanpvolLPFreR.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = ds.Tables[ii].Rows[rowcnt][8].ToString();
                        TampsanpvolLPFreR.Attributes.Append(attributeprkwh1);
                        tamprtcLPFre.AppendChild(TampsanpvolLPFreR);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P2-1-1-1-0";
                        TampsanpcurrLPFre.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "A";
                        TampsanpcurrLPFre.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = ds.Tables[ii].Rows[rowcnt][5].ToString();
                        TampsanpcurrLPFre.Attributes.Append(attributeprkwh1);
                        tamprtcLPFre.AppendChild(TampsanpcurrLPFre);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P2-1-1-1-0";
                        TampsanpcurrLPFreR.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "A";
                        TampsanpcurrLPFreR.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = ds.Tables[ii].Rows[rowcnt][9].ToString();
                        TampsanpcurrLPFreR.Attributes.Append(attributeprkwh1);
                        tamprtcLPFre.AppendChild(TampsanpcurrLPFreR);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P7-1-13-2-0";
                        TampsanpkwhLPFre.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "k";
                        TampsanpkwhLPFre.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = ds.Tables[ii].Rows[rowcnt][3].ToString();
                        TampsanpkwhLPFre.Attributes.Append(attributeprkwh1);
                        tamprtcLPFre.AppendChild(TampsanpkwhLPFre);
                    }
                    if (ds.Tables[ii].Rows[rowcnt][0].ToString() == "CT Bypass" && ds.Tables[ii].Rows[rowcnt][1].ToString() == "Occurrence")
                    {
                        attributert = xml_doc.CreateAttribute("CODE");
                        attributert.Value = ds.Tables[ii].Rows[rowcnt][6].ToString();
                        tamprtcCTBYPASSoc.Attributes.Append(attributert);
                        attributeprkwh1 = xml_doc.CreateAttribute("STATUS");
                        attributeprkwh1.Value = "0";
                        tamprtcCTBYPASSoc.Attributes.Append(attributeprkwh1);
                        attribute1rt = xml_doc.CreateAttribute("TIME");
                        attribute1rt.Value = ds.Tables[ii].Rows[rowcnt][2].ToString();
                        tamprtcCTBYPASSoc.Attributes.Append(attribute1rt);
                        tampevent.AppendChild(tamprtcCTBYPASSoc);

                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P1-1-1-1-0";
                        TampsanpvolCTBYPASSoc.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "V";
                        TampsanpvolCTBYPASSoc.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = ds.Tables[ii].Rows[rowcnt][4].ToString();
                        TampsanpvolCTBYPASSoc.Attributes.Append(attributeprkwh1);
                        tamprtcCTBYPASSoc.AppendChild(TampsanpvolCTBYPASSoc);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P1-1-1-1-0";
                        TampsanpvolCTBYPASSocR.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "Vr";
                        TampsanpvolCTBYPASSocR.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = ds.Tables[ii].Rows[rowcnt][8].ToString();
                        TampsanpvolCTBYPASSocR.Attributes.Append(attributeprkwh1);
                        tamprtcCTBYPASSoc.AppendChild(TampsanpvolCTBYPASSocR);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P2-1-1-1-0";
                        TampsanpcurrCTBYPASSoc.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "A";
                        TampsanpcurrCTBYPASSoc.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = ds.Tables[ii].Rows[rowcnt][5].ToString();
                        TampsanpcurrCTBYPASSoc.Attributes.Append(attributeprkwh1);
                        tamprtcCTBYPASSoc.AppendChild(TampsanpcurrCTBYPASSoc);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P2-1-1-1-0";
                        TampsanpcurrCTBYPASSocR.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "A";
                        TampsanpcurrCTBYPASSocR.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = ds.Tables[ii].Rows[rowcnt][9].ToString();
                        TampsanpcurrCTBYPASSocR.Attributes.Append(attributeprkwh1);
                        tamprtcCTBYPASSoc.AppendChild(TampsanpcurrCTBYPASSocR);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P7-1-13-2-0";
                        TampsanpkwhCTBYPASSoc.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "k";
                        TampsanpkwhCTBYPASSoc.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = ds.Tables[ii].Rows[rowcnt][3].ToString();
                        TampsanpkwhCTBYPASSoc.Attributes.Append(attributeprkwh1);
                        tamprtcCTBYPASSoc.AppendChild(TampsanpkwhCTBYPASSoc);
                    }
                    if (ds.Tables[ii].Rows[rowcnt][0].ToString() == "CT Bypass" && ds.Tables[ii].Rows[rowcnt][1].ToString() == "Restoration")
                    {
                        attributert = xml_doc.CreateAttribute("CODE");
                        attributert.Value = ds.Tables[ii].Rows[rowcnt][6].ToString();
                        tamprtcCTBYPASSre.Attributes.Append(attributert);
                        attributeprkwh1 = xml_doc.CreateAttribute("STATUS");
                        attributeprkwh1.Value = "1";
                        tamprtcCTBYPASSre.Attributes.Append(attributeprkwh1);
                        attribute1rt = xml_doc.CreateAttribute("TIME");
                        attribute1rt.Value = ds.Tables[ii].Rows[rowcnt][2].ToString();
                        tamprtcCTBYPASSre.Attributes.Append(attribute1rt);
                        tampevent.AppendChild(tamprtcCTBYPASSre);

                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P1-1-1-1-0";
                        TampsanpvolCTBYPASSre.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "V";
                        TampsanpvolCTBYPASSre.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = ds.Tables[ii].Rows[rowcnt][4].ToString();
                        TampsanpvolCTBYPASSre.Attributes.Append(attributeprkwh1);
                        tamprtcCTBYPASSre.AppendChild(TampsanpvolCTBYPASSre);
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        //
                        attributeprkwh2.Value = "P1-1-1-1-0";
                        TampsanpvolCTBYPASSreR.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "Vr";
                        TampsanpvolCTBYPASSreR.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = ds.Tables[ii].Rows[rowcnt][8].ToString();
                        TampsanpvolCTBYPASSreR.Attributes.Append(attributeprkwh1);
                        tamprtcCTBYPASSre.AppendChild(TampsanpvolCTBYPASSreR);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P2-1-1-1-0";
                        TampsanpcurrCTBYPASSre.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "A";
                        TampsanpcurrCTBYPASSre.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = ds.Tables[ii].Rows[rowcnt][5].ToString();
                        TampsanpcurrCTBYPASSre.Attributes.Append(attributeprkwh1);
                        tamprtcCTBYPASSre.AppendChild(TampsanpcurrCTBYPASSre);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P2-1-1-1-0";
                        TampsanpcurrCTBYPASSreR.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "A";
                        TampsanpcurrCTBYPASSreR.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = ds.Tables[ii].Rows[rowcnt][8].ToString();
                        TampsanpcurrCTBYPASSreR.Attributes.Append(attributeprkwh1);
                        tamprtcCTBYPASSre.AppendChild(TampsanpcurrCTBYPASSreR);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P7-1-13-2-0";
                        TampsanpkwhCTBYPASSre.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "k";
                        TampsanpkwhCTBYPASSre.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = ds.Tables[ii].Rows[rowcnt][3].ToString();
                        TampsanpkwhCTBYPASSre.Attributes.Append(attributeprkwh1);
                        tamprtcCTBYPASSre.AppendChild(TampsanpkwhCTBYPASSre);
                    }
                    if (ds.Tables[ii].Rows[rowcnt][0].ToString() == "Over Current" && ds.Tables[ii].Rows[rowcnt][1].ToString() == "Occurrence")
                    {
                        attributert = xml_doc.CreateAttribute("CODE");
                        attributert.Value = ds.Tables[ii].Rows[rowcnt][6].ToString();
                        tamprtcOVERCURRoc.Attributes.Append(attributert);
                        attributeprkwh1 = xml_doc.CreateAttribute("STATUS");
                        attributeprkwh1.Value = "0";
                        tamprtcOVERCURRoc.Attributes.Append(attributeprkwh1);
                        attribute1rt = xml_doc.CreateAttribute("TIME");
                        attribute1rt.Value = ds.Tables[ii].Rows[rowcnt][2].ToString();
                        tamprtcOVERCURRoc.Attributes.Append(attribute1rt);
                        tampevent.AppendChild(tamprtcOVERCURRoc);

                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P1-1-1-1-0";
                        TampsanpvolOVERCURRoc.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "V";
                        TampsanpvolOVERCURRoc.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = ds.Tables[ii].Rows[rowcnt][4].ToString();
                        TampsanpvolOVERCURRoc.Attributes.Append(attributeprkwh1);
                        tamprtcOVERCURRoc.AppendChild(TampsanpvolOVERCURRoc);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P1-1-1-1-0";
                        TampsanpvolOVERCURRocR.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "Vr";
                        TampsanpvolOVERCURRocR.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = ds.Tables[ii].Rows[rowcnt][8].ToString();
                        TampsanpvolOVERCURRocR.Attributes.Append(attributeprkwh1);
                        tamprtcOVERCURRoc.AppendChild(TampsanpvolOVERCURRocR);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P2-1-1-1-0";
                        TampsanpcurrOVERCURRoc.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "A";
                        TampsanpcurrOVERCURRoc.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = ds.Tables[ii].Rows[rowcnt][5].ToString();
                        TampsanpcurrOVERCURRoc.Attributes.Append(attributeprkwh1);
                        tamprtcOVERCURRoc.AppendChild(TampsanpcurrOVERCURRoc);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P2-1-1-1-0";
                        TampsanpcurrOVERCURRocR.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "A";
                        TampsanpcurrOVERCURRocR.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = ds.Tables[ii].Rows[rowcnt][9].ToString();
                        TampsanpcurrOVERCURRocR.Attributes.Append(attributeprkwh1);
                        tamprtcOVERCURRoc.AppendChild(TampsanpcurrOVERCURRocR);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P7-1-13-2-0";
                        TampsanpkwhOVERCURRoc.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "k";
                        TampsanpkwhOVERCURRoc.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = ds.Tables[ii].Rows[rowcnt][3].ToString();
                        TampsanpkwhOVERCURRoc.Attributes.Append(attributeprkwh1);
                        tamprtcOVERCURRoc.AppendChild(TampsanpkwhOVERCURRoc);
                    }
                    if (ds.Tables[ii].Rows[rowcnt][0].ToString() == "Over Current" && ds.Tables[ii].Rows[rowcnt][1].ToString() == "Restoration")
                    {
                        attributert = xml_doc.CreateAttribute("CODE");
                        attributert.Value = ds.Tables[ii].Rows[rowcnt][6].ToString();
                        tamprtcOVERCURRre.Attributes.Append(attributert);
                        attributeprkwh1 = xml_doc.CreateAttribute("STATUS");
                        attributeprkwh1.Value = "1";
                        tamprtcOVERCURRre.Attributes.Append(attributeprkwh1);
                        attribute1rt = xml_doc.CreateAttribute("TIME");
                        attribute1rt.Value = ds.Tables[ii].Rows[rowcnt][2].ToString();
                        tamprtcOVERCURRre.Attributes.Append(attribute1rt);
                        tampevent.AppendChild(tamprtcOVERCURRre);

                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P1-1-1-1-0";
                        TampsanpvolOVERCURRre.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "V";
                        TampsanpvolOVERCURRre.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = ds.Tables[ii].Rows[rowcnt][4].ToString();
                        TampsanpvolOVERCURRre.Attributes.Append(attributeprkwh1);
                        tamprtcOVERCURRre.AppendChild(TampsanpvolOVERCURRre);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P1-1-1-1-0";
                        TampsanpvolOVERCURRreR.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "Vr";
                        TampsanpvolOVERCURRreR.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = ds.Tables[ii].Rows[rowcnt][8].ToString();
                        TampsanpvolOVERCURRreR.Attributes.Append(attributeprkwh1);
                        tamprtcOVERCURRre.AppendChild(TampsanpvolOVERCURRreR);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P2-1-1-1-0";
                        TampsanpcurrOVERCURRre.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "A";
                        TampsanpcurrOVERCURRre.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = ds.Tables[ii].Rows[rowcnt][5].ToString();
                        TampsanpcurrOVERCURRre.Attributes.Append(attributeprkwh1);
                        tamprtcOVERCURRre.AppendChild(TampsanpcurrOVERCURRre);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P2-1-1-1-0";
                        TampsanpcurrOVERCURRreR.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "A";
                        TampsanpcurrOVERCURRreR.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = ds.Tables[ii].Rows[rowcnt][9].ToString();
                        TampsanpcurrOVERCURRreR.Attributes.Append(attributeprkwh1);
                        tamprtcOVERCURRre.AppendChild(TampsanpcurrOVERCURRreR);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P7-1-13-2-0";
                        TampsanpkwhOVERCURRre.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "k";
                        TampsanpkwhOVERCURRre.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = ds.Tables[ii].Rows[rowcnt][3].ToString();
                        TampsanpkwhOVERCURRre.Attributes.Append(attributeprkwh1);
                        tamprtcOVERCURRre.AppendChild(TampsanpkwhOVERCURRre);
                    }
                    if (ds.Tables[ii].Rows[rowcnt][0].ToString() == "Over Voltage" && ds.Tables[ii].Rows[rowcnt][1].ToString() == "Occurrence")
                    {
                        attributert = xml_doc.CreateAttribute("CODE");
                        attributert.Value = ds.Tables[ii].Rows[rowcnt][6].ToString();
                        tamprtcOVERVOLToc.Attributes.Append(attributert);
                        attributeprkwh1 = xml_doc.CreateAttribute("STATUS");
                        attributeprkwh1.Value = "0";
                        tamprtcOVERVOLToc.Attributes.Append(attributeprkwh1);
                        attribute1rt = xml_doc.CreateAttribute("TIME");
                        attribute1rt.Value = ds.Tables[ii].Rows[rowcnt][2].ToString();
                        tamprtcOVERVOLToc.Attributes.Append(attribute1rt);
                        tampevent.AppendChild(tamprtcOVERVOLToc);

                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P1-1-1-1-0";
                        TampsanpvolOVERVOLToc.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "V";
                        TampsanpvolOVERVOLToc.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = ds.Tables[ii].Rows[rowcnt][4].ToString();
                        TampsanpvolOVERVOLToc.Attributes.Append(attributeprkwh1);
                        tamprtcOVERVOLToc.AppendChild(TampsanpvolOVERVOLToc);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P1-1-1-1-0";
                        TampsanpvolOVERVOLTocR.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "Vr";
                        TampsanpvolOVERVOLTocR.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = ds.Tables[ii].Rows[rowcnt][8].ToString();
                        TampsanpvolOVERVOLTocR.Attributes.Append(attributeprkwh1);
                        tamprtcOVERVOLToc.AppendChild(TampsanpvolOVERVOLTocR);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P2-1-1-1-0";
                        TampsanpcurrOVERVOLToc.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "A";
                        TampsanpcurrOVERVOLToc.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = ds.Tables[ii].Rows[rowcnt][5].ToString();
                        TampsanpcurrOVERVOLToc.Attributes.Append(attributeprkwh1);
                        tamprtcOVERVOLToc.AppendChild(TampsanpcurrOVERVOLToc);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P2-1-1-1-0";
                        TampsanpcurrOVERVOLTocR.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "A";
                        TampsanpcurrOVERVOLTocR.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = ds.Tables[ii].Rows[rowcnt][9].ToString();
                        TampsanpcurrOVERVOLTocR.Attributes.Append(attributeprkwh1);
                        tamprtcOVERVOLToc.AppendChild(TampsanpcurrOVERVOLTocR);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P7-1-13-2-0";
                        TampsanpkwhOVERVOLToc.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "k";
                        TampsanpkwhOVERVOLToc.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = ds.Tables[ii].Rows[rowcnt][3].ToString();
                        TampsanpkwhOVERVOLToc.Attributes.Append(attributeprkwh1);
                        tamprtcOVERVOLToc.AppendChild(TampsanpkwhOVERVOLToc);
                    }
                    if (ds.Tables[ii].Rows[rowcnt][0].ToString() == "Over Voltage" && ds.Tables[ii].Rows[rowcnt][1].ToString() == "Restoration")
                    {
                        attributert = xml_doc.CreateAttribute("CODE");
                        attributert.Value = ds.Tables[ii].Rows[rowcnt][6].ToString();
                        tamprtcOVERVOLTre.Attributes.Append(attributert);
                        attributeprkwh1 = xml_doc.CreateAttribute("STATUS");
                        attributeprkwh1.Value = "1";
                        tamprtcOVERVOLTre.Attributes.Append(attributeprkwh1);
                        attribute1rt = xml_doc.CreateAttribute("TIME");
                        attribute1rt.Value = ds.Tables[ii].Rows[rowcnt][2].ToString();
                        tamprtcOVERVOLTre.Attributes.Append(attribute1rt);
                        tampevent.AppendChild(tamprtcOVERVOLTre);

                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P1-1-1-1-0";
                        TampsanpvolOVERVOLTre.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "V";
                        TampsanpvolOVERVOLTre.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = ds.Tables[ii].Rows[rowcnt][4].ToString();
                        TampsanpvolOVERVOLTre.Attributes.Append(attributeprkwh1);
                        tamprtcOVERVOLTre.AppendChild(TampsanpvolOVERVOLTre);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P1-1-1-1-0";
                        TampsanpvolOVERVOLTreR.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "Vr";
                        TampsanpvolOVERVOLTreR.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = ds.Tables[ii].Rows[rowcnt][8].ToString();
                        TampsanpvolOVERVOLTreR.Attributes.Append(attributeprkwh1);
                        tamprtcOVERVOLTre.AppendChild(TampsanpvolOVERVOLTreR);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P2-1-1-1-0";
                        TampsanpcurrOVERVOLTre.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "A";
                        TampsanpcurrOVERVOLTre.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = ds.Tables[ii].Rows[rowcnt][5].ToString();
                        TampsanpcurrOVERVOLTre.Attributes.Append(attributeprkwh1);
                        tamprtcOVERVOLTre.AppendChild(TampsanpcurrOVERVOLTre);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P2-1-1-1-0";
                        TampsanpcurrOVERVOLTreR.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "A";
                        TampsanpcurrOVERVOLTreR.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = ds.Tables[ii].Rows[rowcnt][9].ToString();
                        TampsanpcurrOVERVOLTreR.Attributes.Append(attributeprkwh1);
                        tamprtcOVERVOLTre.AppendChild(TampsanpcurrOVERVOLTreR);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P7-1-13-2-0";
                        TampsanpkwhOVERVOLTre.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "k";
                        TampsanpkwhOVERVOLTre.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = ds.Tables[ii].Rows[rowcnt][3].ToString();
                        TampsanpkwhOVERVOLTre.Attributes.Append(attributeprkwh1);
                        tamprtcOVERVOLTre.AppendChild(TampsanpkwhOVERVOLTre);
                    }
                    if (ds.Tables[ii].Rows[rowcnt][0].ToString() == "Low Voltage" && ds.Tables[ii].Rows[rowcnt][1].ToString() == "Occurrence")
                    {
                        attributert = xml_doc.CreateAttribute("CODE");
                        attributert.Value = ds.Tables[ii].Rows[rowcnt][6].ToString();
                        tamprtcLowVOLToc.Attributes.Append(attributert);
                        attributeprkwh1 = xml_doc.CreateAttribute("STATUS");
                        attributeprkwh1.Value = "0";
                        tamprtcLowVOLToc.Attributes.Append(attributeprkwh1);
                        attribute1rt = xml_doc.CreateAttribute("TIME");
                        attribute1rt.Value = ds.Tables[ii].Rows[rowcnt][2].ToString();
                        tamprtcLowVOLToc.Attributes.Append(attribute1rt);
                        tampevent.AppendChild(tamprtcLowVOLToc);

                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P1-1-1-1-0";
                        TampsanpvolLowVOLToc.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "V";
                        TampsanpvolLowVOLToc.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = ds.Tables[ii].Rows[rowcnt][4].ToString();
                        TampsanpvolLowVOLToc.Attributes.Append(attributeprkwh1);
                        tamprtcLowVOLToc.AppendChild(TampsanpvolLowVOLToc);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P1-1-1-1-0";
                        TampsanpvolLowVOLTocR.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "Vr";
                        TampsanpvolLowVOLTocR.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = ds.Tables[ii].Rows[rowcnt][8].ToString();
                        TampsanpvolLowVOLTocR.Attributes.Append(attributeprkwh1);
                        tamprtcLowVOLToc.AppendChild(TampsanpvolLowVOLTocR);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P2-1-1-1-0";
                        TampsanpcurrLowVOLToc.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "A";
                        TampsanpcurrLowVOLToc.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = ds.Tables[ii].Rows[rowcnt][5].ToString();
                        TampsanpcurrLowVOLToc.Attributes.Append(attributeprkwh1);
                        tamprtcLowVOLToc.AppendChild(TampsanpcurrLowVOLToc);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P2-1-1-1-0";
                        TampsanpcurrLowVOLTocR.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "A";
                        TampsanpcurrLowVOLTocR.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = ds.Tables[ii].Rows[rowcnt][9].ToString();
                        TampsanpcurrLowVOLTocR.Attributes.Append(attributeprkwh1);
                        tamprtcLowVOLToc.AppendChild(TampsanpcurrLowVOLTocR);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P7-1-13-2-0";
                        TampsanpkwhLowVOLToc.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "k";
                        TampsanpkwhLowVOLToc.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = ds.Tables[ii].Rows[rowcnt][3].ToString();
                        TampsanpkwhLowVOLToc.Attributes.Append(attributeprkwh1);
                        tamprtcLowVOLToc.AppendChild(TampsanpkwhLowVOLToc);
                    }
                    if (ds.Tables[ii].Rows[rowcnt][0].ToString() == "Low Voltage" && ds.Tables[ii].Rows[rowcnt][1].ToString() == "Restoration")
                    {
                        attributert = xml_doc.CreateAttribute("CODE");
                        attributert.Value = ds.Tables[ii].Rows[rowcnt][6].ToString();
                        tamprtcLowVOLTre.Attributes.Append(attributert);
                        attributeprkwh1 = xml_doc.CreateAttribute("STATUS");
                        attributeprkwh1.Value = "1";
                        tamprtcLowVOLTre.Attributes.Append(attributeprkwh1);
                        attribute1rt = xml_doc.CreateAttribute("TIME");
                        attribute1rt.Value = ds.Tables[ii].Rows[rowcnt][2].ToString();
                        tamprtcLowVOLTre.Attributes.Append(attribute1rt);
                        tampevent.AppendChild(tamprtcLowVOLTre);

                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P1-1-1-1-0";
                        TampsanpvolLowVOLTre.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "V";
                        TampsanpvolLowVOLTre.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = ds.Tables[ii].Rows[rowcnt][4].ToString();
                        TampsanpvolLowVOLTre.Attributes.Append(attributeprkwh1);
                        tamprtcLowVOLTre.AppendChild(TampsanpvolLowVOLTre);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P1-1-1-1-0";
                        TampsanpvolLowVOLTreR.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "Vr";
                        TampsanpvolLowVOLTreR.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = ds.Tables[ii].Rows[rowcnt][8].ToString();
                        TampsanpvolLowVOLTreR.Attributes.Append(attributeprkwh1);
                        tamprtcLowVOLTre.AppendChild(TampsanpvolLowVOLTreR);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P2-1-1-1-0";
                        TampsanpcurrLowVOLTre.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "A";
                        TampsanpcurrLowVOLTre.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = ds.Tables[ii].Rows[rowcnt][5].ToString();
                        TampsanpcurrLowVOLTre.Attributes.Append(attributeprkwh1);
                        tamprtcLowVOLTre.AppendChild(TampsanpcurrLowVOLTre);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P2-1-1-1-0";
                        TampsanpcurrLowVOLTreR.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "A";
                        TampsanpcurrLowVOLTreR.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = ds.Tables[ii].Rows[rowcnt][9].ToString();
                        TampsanpcurrLowVOLTreR.Attributes.Append(attributeprkwh1);
                        tamprtcLowVOLTre.AppendChild(TampsanpcurrLowVOLTreR);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P7-1-13-2-0";
                        TampsanpkwhLowVOLTre.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "k";
                        TampsanpkwhLowVOLTre.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = ds.Tables[ii].Rows[rowcnt][3].ToString();
                        TampsanpkwhLowVOLTre.Attributes.Append(attributeprkwh1);
                        tamprtcLowVOLTre.AppendChild(TampsanpkwhLowVOLTre);
                    }
                    if (ds.Tables[ii].Rows[rowcnt][0].ToString() == "Voltage Unbalance" && ds.Tables[ii].Rows[rowcnt][1].ToString() == "Occurrence")
                    {
                        attributert = xml_doc.CreateAttribute("CODE");
                        attributert.Value = ds.Tables[ii].Rows[rowcnt][6].ToString();
                        tamprtcVOLUNBALoc.Attributes.Append(attributert);
                        attributeprkwh1 = xml_doc.CreateAttribute("STATUS");
                        attributeprkwh1.Value = "0";
                        tamprtcVOLUNBALoc.Attributes.Append(attributeprkwh1);
                        attribute1rt = xml_doc.CreateAttribute("TIME");
                        attribute1rt.Value = ds.Tables[ii].Rows[rowcnt][2].ToString();
                        tamprtcVOLUNBALoc.Attributes.Append(attribute1rt);
                        tampevent.AppendChild(tamprtcVOLUNBALoc);

                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P1-1-1-1-0";
                        TampsanpvolVOLUNBALoc.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "V";
                        TampsanpvolVOLUNBALoc.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = ds.Tables[ii].Rows[rowcnt][4].ToString();
                        TampsanpvolVOLUNBALoc.Attributes.Append(attributeprkwh1);
                        tamprtcVOLUNBALoc.AppendChild(TampsanpvolVOLUNBALoc);
                        //

                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P1-1-1-1-0";
                        TampsanpvolVOLUNBALocR.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "Vr";
                        TampsanpvolVOLUNBALocR.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = ds.Tables[ii].Rows[rowcnt][8].ToString();
                        TampsanpvolVOLUNBALocR.Attributes.Append(attributeprkwh1);
                        tamprtcVOLUNBALoc.AppendChild(TampsanpvolVOLUNBALocR);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P2-1-1-1-0";
                        TampsanpcurrVOLUNBALoc.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "A";
                        TampsanpcurrVOLUNBALoc.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = ds.Tables[ii].Rows[rowcnt][5].ToString();
                        TampsanpcurrVOLUNBALoc.Attributes.Append(attributeprkwh1);
                        tamprtcVOLUNBALoc.AppendChild(TampsanpcurrVOLUNBALoc);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P2-1-1-1-0";
                        TampsanpcurrVOLUNBALocR.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "A";
                        TampsanpcurrVOLUNBALocR.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = ds.Tables[ii].Rows[rowcnt][9].ToString();
                        TampsanpcurrVOLUNBALocR.Attributes.Append(attributeprkwh1);
                        tamprtcVOLUNBALoc.AppendChild(TampsanpcurrVOLUNBALocR);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P7-1-13-2-0";
                        TampsanpkwhVOLUNBALoc.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "k";
                        TampsanpkwhVOLUNBALoc.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = ds.Tables[ii].Rows[rowcnt][3].ToString();
                        TampsanpkwhVOLUNBALoc.Attributes.Append(attributeprkwh1);
                        tamprtcVOLUNBALoc.AppendChild(TampsanpkwhVOLUNBALoc);
                    }
                    if (ds.Tables[ii].Rows[rowcnt][0].ToString() == "Voltage Unbalance" && ds.Tables[ii].Rows[rowcnt][1].ToString() == "Restoration")
                    {
                        attributert = xml_doc.CreateAttribute("CODE");
                        attributert.Value = ds.Tables[ii].Rows[rowcnt][6].ToString();
                        tamprtcVOLUNBALre.Attributes.Append(attributert);
                        attributeprkwh1 = xml_doc.CreateAttribute("STATUS");
                        attributeprkwh1.Value = "1";
                        tamprtcVOLUNBALre.Attributes.Append(attributeprkwh1);
                        attribute1rt = xml_doc.CreateAttribute("TIME");
                        attribute1rt.Value = ds.Tables[ii].Rows[rowcnt][2].ToString();
                        tamprtcVOLUNBALre.Attributes.Append(attribute1rt);
                        tampevent.AppendChild(tamprtcVOLUNBALre);

                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P1-1-1-1-0";
                        TampsanpvolVOLUNBALre.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "V";
                        TampsanpvolVOLUNBALre.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = ds.Tables[ii].Rows[rowcnt][4].ToString();
                        TampsanpvolVOLUNBALre.Attributes.Append(attributeprkwh1);
                        tamprtcVOLUNBALre.AppendChild(TampsanpvolVOLUNBALre);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P1-1-1-1-0";
                        TampsanpvolVOLUNBALreR.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "Vr";
                        TampsanpvolVOLUNBALreR.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = ds.Tables[ii].Rows[rowcnt][8].ToString();
                        TampsanpvolVOLUNBALreR.Attributes.Append(attributeprkwh1);
                        tamprtcVOLUNBALre.AppendChild(TampsanpvolVOLUNBALreR);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P2-1-1-1-0";
                        TampsanpcurrVOLUNBALre.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "A";
                        TampsanpcurrVOLUNBALre.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = ds.Tables[ii].Rows[rowcnt][5].ToString();
                        TampsanpcurrVOLUNBALre.Attributes.Append(attributeprkwh1);
                        tamprtcVOLUNBALre.AppendChild(TampsanpcurrVOLUNBALre);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P2-1-1-1-0";
                        TampsanpcurrVOLUNBALreR.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "A";
                        TampsanpcurrVOLUNBALreR.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = ds.Tables[ii].Rows[rowcnt][9].ToString();
                        TampsanpcurrVOLUNBALreR.Attributes.Append(attributeprkwh1);
                        tamprtcVOLUNBALre.AppendChild(TampsanpcurrVOLUNBALreR);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P7-1-13-2-0";
                        TampsanpkwhVOLUNBALre.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "k";
                        TampsanpkwhVOLUNBALre.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = ds.Tables[ii].Rows[rowcnt][3].ToString();
                        TampsanpkwhVOLUNBALre.Attributes.Append(attributeprkwh1);
                        tamprtcVOLUNBALre.AppendChild(TampsanpkwhVOLUNBALre);
                    }
                    if (ds.Tables[ii].Rows[rowcnt][0].ToString() == "Current Unbalance" && ds.Tables[ii].Rows[rowcnt][1].ToString() == "Occurrence")
                    {
                        attributert = xml_doc.CreateAttribute("CODE");
                        attributert.Value = ds.Tables[ii].Rows[rowcnt][6].ToString();
                        tamprtcCURRUNBALoc.Attributes.Append(attributert);
                        attributeprkwh1 = xml_doc.CreateAttribute("STATUS");
                        attributeprkwh1.Value = "0";
                        tamprtcCURRUNBALoc.Attributes.Append(attributeprkwh1);
                        attribute1rt = xml_doc.CreateAttribute("TIME");
                        attribute1rt.Value = ds.Tables[ii].Rows[rowcnt][2].ToString();
                        tamprtcCURRUNBALoc.Attributes.Append(attribute1rt);
                        tampevent.AppendChild(tamprtcCURRUNBALoc);

                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P1-1-1-1-0";
                        TampsanpvolCURRUNBALoc.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "V";
                        TampsanpvolCURRUNBALoc.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");

                        attributeprkwh1.Value = ds.Tables[ii].Rows[rowcnt][4].ToString();
                        TampsanpvolCURRUNBALoc.Attributes.Append(attributeprkwh1);
                        tamprtcCURRUNBALoc.AppendChild(TampsanpvolCURRUNBALoc);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P1-1-1-1-0";
                        TampsanpvolCURRUNBALocR.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "Vr";
                        TampsanpvolCURRUNBALocR.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");

                        attributeprkwh1.Value = ds.Tables[ii].Rows[rowcnt][8].ToString();
                        TampsanpvolCURRUNBALocR.Attributes.Append(attributeprkwh1);
                        tamprtcCURRUNBALoc.AppendChild(TampsanpvolCURRUNBALocR);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P2-1-1-1-0";
                        TampsanpcurrCURRUNBALoc.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "A";
                        TampsanpcurrCURRUNBALoc.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = ds.Tables[ii].Rows[rowcnt][5].ToString();
                        TampsanpcurrCURRUNBALoc.Attributes.Append(attributeprkwh1);
                        tamprtcCURRUNBALoc.AppendChild(TampsanpcurrCURRUNBALoc);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P2-1-1-1-0";
                        TampsanpcurrCURRUNBALocR.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "A";
                        TampsanpcurrCURRUNBALocR.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = ds.Tables[ii].Rows[rowcnt][9].ToString();
                        TampsanpcurrCURRUNBALocR.Attributes.Append(attributeprkwh1);
                        tamprtcCURRUNBALoc.AppendChild(TampsanpcurrCURRUNBALocR);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P7-1-13-2-0";
                        TampsanpkwhCURRUNBALoc.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "k";
                        TampsanpkwhCURRUNBALoc.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = ds.Tables[ii].Rows[rowcnt][3].ToString();
                        TampsanpkwhCURRUNBALoc.Attributes.Append(attributeprkwh1);
                        tamprtcCURRUNBALoc.AppendChild(TampsanpkwhCURRUNBALoc);
                    }
                    if (ds.Tables[ii].Rows[rowcnt][0].ToString() == "Current Unbalance" && ds.Tables[ii].Rows[rowcnt][1].ToString() == "Restoration")
                    {
                        attributert = xml_doc.CreateAttribute("CODE");
                        attributert.Value = ds.Tables[ii].Rows[rowcnt][6].ToString();
                        tamprtcCURRUNBALre.Attributes.Append(attributert);
                        attributeprkwh1 = xml_doc.CreateAttribute("STATUS");
                        attributeprkwh1.Value = "1";
                        tamprtcCURRUNBALre.Attributes.Append(attributeprkwh1);
                        attribute1rt = xml_doc.CreateAttribute("TIME");
                        attribute1rt.Value = ds.Tables[ii].Rows[rowcnt][2].ToString();
                        tamprtcCURRUNBALre.Attributes.Append(attribute1rt);
                        tampevent.AppendChild(tamprtcCURRUNBALre);

                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P1-1-1-1-0";
                        TampsanpvolCURRUNBALre.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "V";
                        TampsanpvolCURRUNBALre.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = ds.Tables[ii].Rows[rowcnt][4].ToString();
                        TampsanpvolCURRUNBALre.Attributes.Append(attributeprkwh1);
                        tamprtcCURRUNBALre.AppendChild(TampsanpvolCURRUNBALre);
                        //

                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P1-1-1-1-0";
                        TampsanpvolCURRUNBALreR.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "Vr";
                        TampsanpvolCURRUNBALreR.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = ds.Tables[ii].Rows[rowcnt][8].ToString();
                        TampsanpvolCURRUNBALreR.Attributes.Append(attributeprkwh1);
                        tamprtcCURRUNBALre.AppendChild(TampsanpvolCURRUNBALreR);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P2-1-1-1-0";
                        TampsanpcurrCURRUNBALre.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "A";
                        TampsanpcurrCURRUNBALre.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = ds.Tables[ii].Rows[rowcnt][5].ToString();
                        TampsanpcurrCURRUNBALre.Attributes.Append(attributeprkwh1);
                        tamprtcCURRUNBALre.AppendChild(TampsanpcurrCURRUNBALre);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P2-1-1-1-0";
                        TampsanpcurrCURRUNBALreR.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "A";
                        TampsanpcurrCURRUNBALreR.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = ds.Tables[ii].Rows[rowcnt][9].ToString();
                        TampsanpcurrCURRUNBALreR.Attributes.Append(attributeprkwh1);
                        tamprtcCURRUNBALre.AppendChild(TampsanpcurrCURRUNBALreR);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P7-1-13-2-0";
                        TampsanpkwhCURRUNBALre.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "k";
                        TampsanpkwhCURRUNBALre.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = ds.Tables[ii].Rows[rowcnt][3].ToString();
                        TampsanpkwhCURRUNBALre.Attributes.Append(attributeprkwh1);
                        tamprtcCURRUNBALre.AppendChild(TampsanpkwhCURRUNBALre);
                    }
                    //  tampevent.AppendChild(tamprtc);
                    //   tampevent.AppendChild(tampevent);
                    //  ind++;
                    rowcnt++;
                  
                    //    }
                }
                  ii++;


                }
               
                    //    }
                



        //    }
                //   Meter.AppendChild(Tempkwh_prsnt);
                //  Meter31.AppendChild(prsntrtc);
                Meter.AppendChild(Meter31);

                Meter.AppendChild(tampevent);
                //   Meter.AppendChild(TempkWh_H1);
                //   Meter.AppendChild(TempkWh_H2);
                //   Meter.AppendChild(TempkWh_H3);
                //  Meter.AppendChild(TempkWh_H4);
                //  Meter.AppendChild(TempkWh_H5);
                //   Meter.AppendChild(TempkWh_H6);
                // Meter.AppendChild(Tempmd_prsnt);
                //Meter.AppendChild(Tempmd_H1);
                //Meter.AppendChild(Tempmd_H2);
                //Meter.AppendChild(Tempmd_H3);
                //Meter.AppendChild(Tempmd_H4);
                //Meter.AppendChild(Tempmd_H5);
                //Meter.AppendChild(Tempmd_H6);

                //Meter.AppendChild(Tempevent_type);
                //Meter.AppendChild(Tempneu_occur);
                //Meter.AppendChild(Tempneu_restore);
                //Meter.AppendChild(Temprev_occur);
                //Meter.AppendChild(Temprev_restore);
                //Meter.AppendChild(Tempearth_occur);
                //Meter.AppendChild(Tempearth_restore);
                Meter.AppendChild(Tempreading_dttime);
                Meter.AppendChild(Tempreporting_dttime);
                //  XmlElement root1 = xml_doc.CreateElement("D3");
                //  root.AppendChild(root1);

            }
            xml_doc.AppendChild(declaration);
            xml_doc.AppendChild(comment);
            root.AppendChild(root1);
            xml_doc.AppendChild(root);

            //  xml_doc.AppendChild(root);

            xml_doc.Save(PATH);
            MessageBox.Show("xml file create successfully");
        }
     
        public void XMLfile()
        {
            int i = 0;
            xml_doc = new XmlDocument();
            XmlDeclaration declaration = xml_doc.CreateXmlDeclaration("1.0", "UTF-8", "yes");
            XmlComment comment = xml_doc.CreateComment("This is an XML Generated File");
            XmlElement root = xml_doc.CreateElement("CDF");
            XmlElement root1 = xml_doc.CreateElement("UTILITYTYPE");
            OleDbConnection c = new OleDbConnection(ConfigurationManager.AppSettings["ConnectionString"]);
            c.Open();
            for (int j = 0; j < mtrno.Length; j++)
            {

                //Create neccessary nodes

                // XmlElement Meter2 = xml_doc.CreateElement("D3");
                XmlElement Meter = xml_doc.CreateElement("Meter");

                XmlComment coment = xml_doc.CreateComment((j + 1).ToString() + " Meter Data");
                XmlElement Meter2 = xml_doc.CreateElement("D1");
                //  Meter.AppendChild(Meter2);
                XmlElement Tempmtrno = xml_doc.CreateElement("G1");///mtrno
                XmlElement TempmtrRTC = xml_doc.CreateElement("G2");//mtrtc
                XmlElement TMRIID = xml_doc.CreateElement("G4");///mriid
                XmlElement TMRIRTC = xml_doc.CreateElement("G5");///mrirtc
                XmlElement mfdeatils = xml_doc.CreateElement("G22");
                XmlElement TPcDownloadingDate = xml_doc.CreateElement("G3");//pcdownloadingtime
                XmlElement type = xml_doc.CreateElement("G14");//5-30
                XmlElement type1 = xml_doc.CreateElement("G15");//1ph2w
                // XmlNode userNode = xml_doc.CreateElement("user");
                XmlElement Meter21 = xml_doc.CreateElement("D2");
                XmlElement TInstantaneousLoad = xml_doc.CreateElement("INSTPARAM");
                XmlElement TInstantaneousPowerFactor = xml_doc.CreateElement("INSTPARAM");

                XmlElement TInstantaneousCurrent = xml_doc.CreateElement("INSTPARAM");//current
                XmlElement TInstantaneousCurrentR = xml_doc.CreateElement("INSTPARAM");//current
                XmlElement TInstantaneousCurrentY = xml_doc.CreateElement("INSTPARAM");//current
                XmlElement TInstantaneousCurrentB = xml_doc.CreateElement("INSTPARAM");//current
                XmlElement TInstantaneousVoltage = xml_doc.CreateElement("INSTPARAM");///voltage
                XmlElement TInstantaneousVoltageR = xml_doc.CreateElement("INSTPARAM");///voltage
                XmlElement TInstantaneousVoltageY = xml_doc.CreateElement("INSTPARAM");///voltage
                XmlElement TInstantaneousVoltageB = xml_doc.CreateElement("INSTPARAM");///voltage
                XmlElement TInstantaneouskwh = xml_doc.CreateElement("INSTPARAM");//kwh
                XmlElement TInstantaneousfreq = xml_doc.CreateElement("INSTPARAM");///freq
                //XmlElement TMRIID = xml_doc.CreateElement("MRIID");
                //XmlElement TMRIRTC = xml_doc.CreateElement("MRIRTC");
                XmlElement Meter31 = xml_doc.CreateElement("D3");
                XmlElement prsntrtc = xml_doc.CreateElement("D3-00");
                XmlElement prsntrtc2 = xml_doc.CreateElement("B2");
                XmlElement h1rtc = xml_doc.CreateElement("D3-01");
                XmlElement h1rtc2 = xml_doc.CreateElement("B2");
                XmlElement h2rtc = xml_doc.CreateElement("D3-02");
                XmlElement h2rtc2 = xml_doc.CreateElement("B2");
                XmlElement h3rtc = xml_doc.CreateElement("D3-03");
                XmlElement h3rtc2 = xml_doc.CreateElement("B2");
                XmlElement h4rtc = xml_doc.CreateElement("D3-04");
                XmlElement h4rtc2 = xml_doc.CreateElement("B2");
                XmlElement h5rtc = xml_doc.CreateElement("D3-05");
                XmlElement h5rtc2 = xml_doc.CreateElement("B2");
                XmlElement h6rtc = xml_doc.CreateElement("D3-06");
                XmlElement h6rtc2 = xml_doc.CreateElement("B2");
                XmlElement Tempkwh_prsnt = xml_doc.CreateElement("B3");
                XmlElement Temptod1kwh_prsnt = xml_doc.CreateElement("B4");
                XmlElement Temptod2kwh_prsnt = xml_doc.CreateElement("B4");
                XmlElement Temptod3kwh_prsnt = xml_doc.CreateElement("B4");
                XmlElement Temptod4kwh_prsnt = xml_doc.CreateElement("B4");
                XmlElement Temptod5kwh_prsnt = xml_doc.CreateElement("B4");
                XmlElement Temptod6kwh_prsnt = xml_doc.CreateElement("B4");
                XmlElement Temptod1md_prsnt = xml_doc.CreateElement("B6");
                XmlElement Temptod2md_prsnt = xml_doc.CreateElement("B6");
                XmlElement Temptod3md_prsnt = xml_doc.CreateElement("B6");
                XmlElement Temptod4md_prsnt = xml_doc.CreateElement("B6");
                XmlElement Temptod5md_prsnt = xml_doc.CreateElement("B6");
                XmlElement Temptod6md_prsnt = xml_doc.CreateElement("B6");
                XmlElement Temptod1kwh_h1 = xml_doc.CreateElement("B4");
                XmlElement Temptod2kwh_h1 = xml_doc.CreateElement("B4");
                XmlElement Temptod3kwh_h1 = xml_doc.CreateElement("B4");
                XmlElement Temptod4kwh_h1 = xml_doc.CreateElement("B4");
                XmlElement Temptod5kwh_h1 = xml_doc.CreateElement("B4");
                XmlElement Temptod6kwh_h1 = xml_doc.CreateElement("B4");
                XmlElement Temptod1md_h1 = xml_doc.CreateElement("B6");
                XmlElement Temptod2md_h1 = xml_doc.CreateElement("B6");
                XmlElement Temptod3md_h1 = xml_doc.CreateElement("B6");
                XmlElement Temptod4md_h1 = xml_doc.CreateElement("B6");
                XmlElement Temptod5md_h1 = xml_doc.CreateElement("B6");
                XmlElement Temptod6md_h1 = xml_doc.CreateElement("B6");
                XmlElement Temptod1kwh_h2 = xml_doc.CreateElement("B4");
                XmlElement Temptod2kwh_h2 = xml_doc.CreateElement("B4");
                XmlElement Temptod3kwh_h2 = xml_doc.CreateElement("B4");
                XmlElement Temptod4kwh_h2 = xml_doc.CreateElement("B4");
                XmlElement Temptod5kwh_h2 = xml_doc.CreateElement("B4");
                XmlElement Temptod6kwh_h2 = xml_doc.CreateElement("B4");
                XmlElement Temptod1md_h2 = xml_doc.CreateElement("B6");
                XmlElement Temptod2md_h2 = xml_doc.CreateElement("B6");
                XmlElement Temptod3md_h2 = xml_doc.CreateElement("B6");
                XmlElement Temptod4md_h2 = xml_doc.CreateElement("B6");
                XmlElement Temptod5md_h2 = xml_doc.CreateElement("B6");
                XmlElement Temptod6md_h2 = xml_doc.CreateElement("B6");
                XmlElement Temptod1kwh_h3 = xml_doc.CreateElement("B4");
                XmlElement Temptod2kwh_h3 = xml_doc.CreateElement("B4");
                XmlElement Temptod3kwh_h3 = xml_doc.CreateElement("B4");
                XmlElement Temptod4kwh_h3 = xml_doc.CreateElement("B4");
                XmlElement Temptod5kwh_h3 = xml_doc.CreateElement("B4");
                XmlElement Temptod6kwh_h3 = xml_doc.CreateElement("B4");
                XmlElement Temptod1md_h3 = xml_doc.CreateElement("B6");
                XmlElement Temptod2md_h3 = xml_doc.CreateElement("B6");
                XmlElement Temptod3md_h3 = xml_doc.CreateElement("B6");
                XmlElement Temptod4md_h3 = xml_doc.CreateElement("B6");
                XmlElement Temptod5md_h3 = xml_doc.CreateElement("B6");
                XmlElement Temptod6md_h3 = xml_doc.CreateElement("B6");
                XmlElement Temptod1kwh_h4 = xml_doc.CreateElement("B4");
                XmlElement Temptod2kwh_h4 = xml_doc.CreateElement("B4");
                XmlElement Temptod3kwh_h4 = xml_doc.CreateElement("B4");
                XmlElement Temptod4kwh_h4 = xml_doc.CreateElement("B4");
                XmlElement Temptod5kwh_h4 = xml_doc.CreateElement("B4");
                XmlElement Temptod6kwh_h4 = xml_doc.CreateElement("B4");
                XmlElement Temptod1md_h4 = xml_doc.CreateElement("B6");
                XmlElement Temptod2md_h4 = xml_doc.CreateElement("B6");
                XmlElement Temptod3md_h4 = xml_doc.CreateElement("B6");
                XmlElement Temptod4md_h4 = xml_doc.CreateElement("B6");
                XmlElement Temptod5md_h4 = xml_doc.CreateElement("B6");
                XmlElement Temptod6md_h4 = xml_doc.CreateElement("B6");
                XmlElement Temptod1kwh_h5 = xml_doc.CreateElement("B4");
                XmlElement Temptod2kwh_h5 = xml_doc.CreateElement("B4");
                XmlElement Temptod3kwh_h5 = xml_doc.CreateElement("B4");
                XmlElement Temptod4kwh_h5 = xml_doc.CreateElement("B4");
                XmlElement Temptod5kwh_h5 = xml_doc.CreateElement("B4");
                XmlElement Temptod6kwh_h5 = xml_doc.CreateElement("B4");
                XmlElement Temptod1md_h5 = xml_doc.CreateElement("B6");
                XmlElement Temptod2md_h5 = xml_doc.CreateElement("B6");
                XmlElement Temptod3md_h5 = xml_doc.CreateElement("B6");
                XmlElement Temptod4md_h5 = xml_doc.CreateElement("B6");
                XmlElement Temptod5md_h5 = xml_doc.CreateElement("B6");
                XmlElement Temptod6md_h5 = xml_doc.CreateElement("B6");
                XmlElement Temptod1kwh_h6 = xml_doc.CreateElement("B4");
                XmlElement Temptod2kwh_h6 = xml_doc.CreateElement("B4");
                XmlElement Temptod3kwh_h6 = xml_doc.CreateElement("B4");
                XmlElement Temptod4kwh_h6 = xml_doc.CreateElement("B4");
                XmlElement Temptod5kwh_h6 = xml_doc.CreateElement("B4");
                XmlElement Temptod6kwh_h6 = xml_doc.CreateElement("B4");
                XmlElement Temptod1md_h6 = xml_doc.CreateElement("B6");
                XmlElement Temptod2md_h6 = xml_doc.CreateElement("B6");
                XmlElement Temptod3md_h6 = xml_doc.CreateElement("B6");
                XmlElement Temptod4md_h6 = xml_doc.CreateElement("B6");
                XmlElement Temptod5md_h6 = xml_doc.CreateElement("B6");
                XmlElement Temptod6md_h6 = xml_doc.CreateElement("B6");
                XmlElement TempkWh_H1 = xml_doc.CreateElement("B3");
                XmlElement TempkWh_H2 = xml_doc.CreateElement("B3");
                XmlElement TempkWh_H3 = xml_doc.CreateElement("B3");
                XmlElement TempkWh_H4 = xml_doc.CreateElement("B3");
                XmlElement TempkWh_H5 = xml_doc.CreateElement("B3");
                XmlElement TempkWh_H6 = xml_doc.CreateElement("B3");
                XmlElement Tempmd_prsnt = xml_doc.CreateElement("B5");
                //XmlElement Tempmd_prsnt = xml_doc.CreateElement("MD_Present");
                XmlElement Tempmd_H1 = xml_doc.CreateElement("B5");
                XmlElement Tempmd_H2 = xml_doc.CreateElement("B5");
                XmlElement Tempmd_H3 = xml_doc.CreateElement("B5");
                XmlElement Tempmd_H4 = xml_doc.CreateElement("B5");
                XmlElement Tempmd_H5 = xml_doc.CreateElement("B5");
                XmlElement Tempmd_H6 = xml_doc.CreateElement("B5");
                XmlElement tampevent = xml_doc.CreateElement("D5");
                ///earthocur//
                XmlElement tamprtcearthoc = xml_doc.CreateElement("EVENT");
                XmlElement Tampsanpvolearthoc = xml_doc.CreateElement("SNAPSHOT");
                XmlElement Tampsanpcurrearthoc = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpvolearthocR = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpcurrearthocR = xml_doc.CreateElement("SNAPSHOT");
                XmlElement Tampsanpkwhearthoc = xml_doc.CreateElement("SNAPSHOT");
                ///
                ///earthres///
                XmlElement tamprtcearthre = xml_doc.CreateElement("EVENT");
                XmlElement Tampsanpvolearthre = xml_doc.CreateElement("SNAPSHOT");
                XmlElement Tampsanpcurrearthre = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpvolearthreR = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpcurrearthreR = xml_doc.CreateElement("SNAPSHOT");
                XmlElement Tampsanpkwhearthre = xml_doc.CreateElement("SNAPSHOT");
                ////Neutral occur
                XmlElement tamprtcneuoc = xml_doc.CreateElement("EVENT");
                XmlElement Tampsanpvolneuoc = xml_doc.CreateElement("SNAPSHOT");
                XmlElement Tampsanpcurrneuoc = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpvolneuocR = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpcurrneuocR = xml_doc.CreateElement("SNAPSHOT");
                XmlElement Tampsanpkwhneuoc = xml_doc.CreateElement("SNAPSHOT");
                ///neutral restro

                XmlElement tamprtcneure = xml_doc.CreateElement("EVENT");
                XmlElement Tampsanpvolneure = xml_doc.CreateElement("SNAPSHOT");
                XmlElement Tampsanpcurrneure = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpvolneureR = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpcurrneureR = xml_doc.CreateElement("SNAPSHOT");
                XmlElement Tampsanpkwhneure = xml_doc.CreateElement("SNAPSHOT");
                ////magoccur
                XmlElement tamprtcmagoc = xml_doc.CreateElement("EVENT");
                XmlElement Tampsanpvolmagoc = xml_doc.CreateElement("SNAPSHOT");
                XmlElement Tampsanpcurrmagoc = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpvolmagocR = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpcurrmagocR = xml_doc.CreateElement("SNAPSHOT");
                XmlElement Tampsanpkwhmagoc = xml_doc.CreateElement("SNAPSHOT");
                ///magrest
                XmlElement tamprtcmagre = xml_doc.CreateElement("EVENT");
                XmlElement Tampsanpvolmagre = xml_doc.CreateElement("SNAPSHOT");
                XmlElement Tampsanpcurrmagre = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpvolmagreR = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpcurrmagreR = xml_doc.CreateElement("SNAPSHOT");
                XmlElement Tampsanpkwhmagre = xml_doc.CreateElement("SNAPSHOT");
                //reversco
                XmlElement tamprtcrevoc = xml_doc.CreateElement("EVENT");
                XmlElement Tampsanpvolrevoc = xml_doc.CreateElement("SNAPSHOT");
                XmlElement Tampsanpcurrrevoc = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpvolrevocR = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpcurrrevocR = xml_doc.CreateElement("SNAPSHOT");
                XmlElement Tampsanpkwhrevoc = xml_doc.CreateElement("SNAPSHOT");
                ///resverres
                XmlElement tamprtcrevre = xml_doc.CreateElement("EVENT");
                XmlElement Tampsanpvolrevre = xml_doc.CreateElement("SNAPSHOT");
                XmlElement Tampsanpcurrrevre = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpvolrevreR = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpcurrrevreR = xml_doc.CreateElement("SNAPSHOT");
                XmlElement Tampsanpkwhrevre = xml_doc.CreateElement("SNAPSHOT");
                ///
                //Rreversco
                XmlElement tamprtcRCTREVoc = xml_doc.CreateElement("EVENT");
                XmlElement TampsanpvolRCTREVoc = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpcurrRCTREVoc = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpvolRCTREVocR = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpcurrRCTREVocR = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpkwhRCTREVoc = xml_doc.CreateElement("SNAPSHOT");
                ///Rresverres
                XmlElement tamprtcRCTREVre = xml_doc.CreateElement("EVENT");
                XmlElement TampsanpvolRCTREVre = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpcurrRCTREVre = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpvolRCTREVreR = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpcurrRCTREVreR = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpkwhRCTREVre = xml_doc.CreateElement("SNAPSHOT");

                //Breversco
                XmlElement tamprtcBCTREVoc = xml_doc.CreateElement("EVENT");
                XmlElement TampsanpvolBCTREVoc = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpcurrBCTREVoc = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpvolBCTREVocR = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpcurrBCTREVocR = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpkwhBCTREVoc = xml_doc.CreateElement("SNAPSHOT");
                ///Bresverres
                XmlElement tamprtcBCTREVre = xml_doc.CreateElement("EVENT");
                XmlElement TampsanpvolBCTREVre = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpcurrBCTREVre = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpvolBCTREVreR = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpcurrBCTREVreR = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpkwhBCTREVre = xml_doc.CreateElement("SNAPSHOT");

                //Yreversco
                XmlElement tamprtcYCTREVoc = xml_doc.CreateElement("EVENT");
                XmlElement TampsanpvolYCTREVoc = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpcurrYCTREVoc = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpvolYCTREVocR = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpcurrYCTREVocR = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpkwhYCTREVoc = xml_doc.CreateElement("SNAPSHOT");
                ///Yresverres
                XmlElement tamprtcYCTREVre = xml_doc.CreateElement("EVENT");
                XmlElement TampsanpvolYCTREVre = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpcurrYCTREVre = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpvolYCTREVreR = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpcurrYCTREVreR = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpkwhYCTREVre = xml_doc.CreateElement("SNAPSHOT");


                ///Rctopenre
                XmlElement tamprtcRCTOPre = xml_doc.CreateElement("EVENT");
                XmlElement TampsanpvolRCTOPre = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpcurrRCTOPre = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpvolRCTOPreR = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpcurrRCTOPreR = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpkwhRCTOPre = xml_doc.CreateElement("SNAPSHOT");

                //Rctopenoc
                XmlElement tamprtcRCTOPoc = xml_doc.CreateElement("EVENT");
                XmlElement TampsanpvolRCTOPoc = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpcurrRCTOPoc = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpvolRCTOPocR = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpcurrRCTOPocR = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpkwhRCTOPoc = xml_doc.CreateElement("SNAPSHOT");

                //BCTOPENoc
                XmlElement tamprtcBCTOPoc = xml_doc.CreateElement("EVENT");
                XmlElement TampsanpvolBCTOPoc = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpcurrBCTOPoc = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpvolBCTOPocR = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpcurrBCTOPocR = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpkwhBCTOPoc = xml_doc.CreateElement("SNAPSHOT");
                ///Bctopenre
                XmlElement tamprtcBCTOPre = xml_doc.CreateElement("EVENT");
                XmlElement TampsanpvolBCTOPre = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpcurrBCTOPre = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpvolBCTOPreR = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpcurrBCTOPreR = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpkwhBCTOPre = xml_doc.CreateElement("SNAPSHOT");

                //YCTOPENoc
                XmlElement tamprtcYCTOPoc = xml_doc.CreateElement("EVENT");
                XmlElement TampsanpvolYCTOPoc = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpcurrYCTOPoc = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpvolYCTOPocR = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpcurrYCTOPocR = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpkwhYCTOPoc = xml_doc.CreateElement("SNAPSHOT");
                ///YCTOPENre
                XmlElement tamprtcYCTOPre = xml_doc.CreateElement("EVENT");
                XmlElement TampsanpvolYCTOPre = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpcurrYCTOPre = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpvolYCTOPreR = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpcurrYCTOPreR = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpkwhYCTOPre = xml_doc.CreateElement("SNAPSHOT");


                ///RVTLINKRE
                XmlElement tamprtcRVTLINKre = xml_doc.CreateElement("EVENT");
                XmlElement TampsanpvolRVTLINKre = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpcurrRVTLINKre = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpvolRVTLINKreR = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpcurrRVTLINKreR = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpkwhRVTLINKre = xml_doc.CreateElement("SNAPSHOT");

                //RVTLINKoc
                XmlElement tamprtcRVTLINKoc = xml_doc.CreateElement("EVENT");
                XmlElement TampsanpvolRVTLINKoc = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpcurrRVTLINKoc = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpvolRVTLINKocR = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpcurrRVTLINKocR = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpkwhRVTLINKoc = xml_doc.CreateElement("SNAPSHOT");

                //BVTLINKoc
                XmlElement tamprtcBVTLINKoc = xml_doc.CreateElement("EVENT");
                XmlElement TampsanpvolBVTLINKoc = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpcurrBVTLINKoc = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpvolBVTLINKocR = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpcurrBVTLINKocR = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpkwhBVTLINKoc = xml_doc.CreateElement("SNAPSHOT");
                ///BVTLINKre
                XmlElement tamprtcBVTLINKre = xml_doc.CreateElement("EVENT");
                XmlElement TampsanpvolBVTLINKre = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpcurrBVTLINKre = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpvolBVTLINKreR = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpcurrBVTLINKreR = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpkwhBVTLINKre = xml_doc.CreateElement("SNAPSHOT");

                //YVTLINKoc
                XmlElement tamprtcYVTLINKoc = xml_doc.CreateElement("EVENT");
                XmlElement TampsanpvolYVTLINKoc = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpcurrYVTLINKoc = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpvolYVTLINKocR = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpcurrYVTLINKocR = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpkwhYVTLINKoc = xml_doc.CreateElement("SNAPSHOT");
                ///YVTLINKre
                XmlElement tamprtcYVTLINKre = xml_doc.CreateElement("EVENT");
                XmlElement TampsanpvolYVTLINKre = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpcurrYVTLINKre = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpvolYVTLINKreR = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpcurrYVTLINKreR = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpkwhYVTLINKre = xml_doc.CreateElement("SNAPSHOT");

                ///Very LPF OCCUR

                XmlElement tamprtcLPFoc = xml_doc.CreateElement("EVENT");
                XmlElement TampsanpvolLPFoc = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpcurrLPFoc = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpvolLPFocR = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpcurrLPFocR = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpkwhLPFoc = xml_doc.CreateElement("SNAPSHOT");
                ///Very LPF RESTORE
                XmlElement tamprtcLPFre = xml_doc.CreateElement("EVENT");
                XmlElement TampsanpvolLPFre = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpcurrLPFre = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpvolLPFreR = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpcurrLPFreR = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpkwhLPFre = xml_doc.CreateElement("SNAPSHOT");



                ///CT bYpASS OCCUR

                XmlElement tamprtcCTBYPASSoc = xml_doc.CreateElement("EVENT");
                XmlElement TampsanpvolCTBYPASSoc = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpcurrCTBYPASSoc = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpvolCTBYPASSocR = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpcurrCTBYPASSocR = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpkwhCTBYPASSoc = xml_doc.CreateElement("SNAPSHOT");
                ///CT bYpASS RESTORE
                XmlElement tamprtcCTBYPASSre = xml_doc.CreateElement("EVENT");
                XmlElement TampsanpvolCTBYPASSre = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpcurrCTBYPASSre = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpvolCTBYPASSreR = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpcurrCTBYPASSreR = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpkwhCTBYPASSre = xml_doc.CreateElement("SNAPSHOT");


                ///Over Current OCCUR

                XmlElement tamprtcOVERCURRoc = xml_doc.CreateElement("EVENT");
                XmlElement TampsanpvolOVERCURRoc = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpcurrOVERCURRoc = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpvolOVERCURRocR = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpcurrOVERCURRocR = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpkwhOVERCURRoc = xml_doc.CreateElement("SNAPSHOT");
                ///Over Current  RESTORE
                XmlElement tamprtcOVERCURRre = xml_doc.CreateElement("EVENT");
                XmlElement TampsanpvolOVERCURRre = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpcurrOVERCURRre = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpvolOVERCURRreR = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpcurrOVERCURRreR = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpkwhOVERCURRre = xml_doc.CreateElement("SNAPSHOT");

                ///Over VOLTAGE OCCUR

                XmlElement tamprtcOVERVOLToc = xml_doc.CreateElement("EVENT");
                XmlElement TampsanpvolOVERVOLToc = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpcurrOVERVOLToc = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpvolOVERVOLTocR = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpcurrOVERVOLTocR = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpkwhOVERVOLToc = xml_doc.CreateElement("SNAPSHOT");
                ///Over VOLTAGE  RESTORE
                XmlElement tamprtcOVERVOLTre = xml_doc.CreateElement("EVENT");
                XmlElement TampsanpvolOVERVOLTre = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpcurrOVERVOLTre = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpvolOVERVOLTreR = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpcurrOVERVOLTreR = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpkwhOVERVOLTre = xml_doc.CreateElement("SNAPSHOT");

                ///low voltage OCCUR

                XmlElement tamprtcLowVOLToc = xml_doc.CreateElement("EVENT");
                XmlElement TampsanpvolLowVOLToc = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpcurrLowVOLToc = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpvolLowVOLTocR = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpcurrLowVOLTocR = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpkwhLowVOLToc = xml_doc.CreateElement("SNAPSHOT");
                ///low VOLTAGE  RESTORE
                XmlElement tamprtcLowVOLTre = xml_doc.CreateElement("EVENT");
                XmlElement TampsanpvolLowVOLTre = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpcurrLowVOLTre = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpvolLowVOLTreR = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpcurrLowVOLTreR = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpkwhLowVOLTre = xml_doc.CreateElement("SNAPSHOT");

                ///voltage Unbalance OCCUR
                XmlElement tamprtcVOLUNBALoc = xml_doc.CreateElement("EVENT");
                XmlElement TampsanpvolVOLUNBALoc = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpcurrVOLUNBALoc = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpvolVOLUNBALocR = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpcurrVOLUNBALocR = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpkwhVOLUNBALoc = xml_doc.CreateElement("SNAPSHOT");
                ///VOLTAGE Unbalance  RESTORE
                XmlElement tamprtcVOLUNBALre = xml_doc.CreateElement("EVENT");
                XmlElement TampsanpvolVOLUNBALre = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpcurrVOLUNBALre = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpvolVOLUNBALreR = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpcurrVOLUNBALreR = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpkwhVOLUNBALre = xml_doc.CreateElement("SNAPSHOT");

                ///Current Unbalance OCCUR
                XmlElement tamprtcCURRUNBALoc = xml_doc.CreateElement("EVENT");
                XmlElement TampsanpvolCURRUNBALoc = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpcurrCURRUNBALoc = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpvolCURRUNBALocR = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpcurrCURRUNBALocR = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpkwhCURRUNBALoc = xml_doc.CreateElement("SNAPSHOT");
                ///Current Unbalance  RESTORE
                XmlElement tamprtcCURRUNBALre = xml_doc.CreateElement("EVENT");
                XmlElement TampsanpvolCURRUNBALre = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpcurrCURRUNBALre = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpvolCURRUNBALreR = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpcurrCURRUNBALreR = xml_doc.CreateElement("SNAPSHOT");
                XmlElement TampsanpkwhCURRUNBALre = xml_doc.CreateElement("SNAPSHOT");


                XmlElement Tempevent_type = xml_doc.CreateElement("Event_type");
                XmlElement Tempneu_occur = xml_doc.CreateElement("Neu_occur");
                XmlElement Tempneu_restore = xml_doc.CreateElement("Neu_restore");
                XmlElement Temprev_occur = xml_doc.CreateElement("Rev_occur_dttme");
                XmlElement Temprev_restore = xml_doc.CreateElement("Rev_restore_dttme");
                XmlElement Tempearth_occur = xml_doc.CreateElement("Earth_occur_dttme");
                XmlElement Tempearth_restore = xml_doc.CreateElement("Earth_restore_dttme");
                XmlElement Tempreading_dttime = xml_doc.CreateElement("Reading_dttime");
                XmlElement Tempreporting_dttime = xml_doc.CreateElement("Reporting_dttime");
                // XmlElement root1 = xml_doc.CreateElement("D3");



                //Add the values for each nodes
                if (mtrno.Length != 0)
                {
                    Tempmtrno.InnerText = mtrno[j];
                }
                else
                {
                    Tempmtrno.InnerText = " ";
                }
                if (RTC.Length != 0)
                {
                    TempmtrRTC.InnerText = RTC[j];
                }
                else
                {
                    TempmtrRTC.InnerText = " ";
                }

                type.InnerText = "05-30";
                if (mtrtype[j].Contains("3P-4W"))
                {
                    type1.InnerText = "3ph-4W";
                }
                else
                {
                    type1.InnerText = "1ph-2W";
                }
                //   TInstantaneousLoad.InnerText = InstantaneousLoad[j];
                //   TInstantaneousPowerFactor.InnerText = InstantaneousPowerFactor[j];
                //    TInstantaneousCurrent.InnerText = InstantaneousCurrent[j];
                //    TInstantaneousVoltage.InnerText = InstantaneousVoltage[j];
                TPcDownloadingDate.InnerText = PcDownloadingDate[j];
                TMRIID.InnerText = MRIID[j];
                TMRIRTC.InnerText = MRIRTC[j];
                //Tempkwh.InnerText = "";                    
                //    string tempkwh = kwh[i];
                //    string tempkwhh1 = kwh[i + 1];
                //    string tempkwhh2 = kwh[i + 2];
                //    string tempkwhh3 = kwh[i + 3];
                //    string tempkwhh4 = kwh[i + 4];
                //    string tempkwhh5 = kwh[i + 5];
                //    string tempkwhh6 = kwh[i + 6];
                //     // TempkWh_H1.InnerText = kwh[i + 1];
                //     // TempkWh_H2.InnerText = kwh[i + 2];
                //     // TempkWh_H3.InnerText = kwh[i + 3];
                //    //  TempkWh_H4.InnerText = kwh[i + 4];
                //    //  TempkWh_H5.InnerText = kwh[i + 5];
                //    //  TempkWh_H6.InnerText = kwh[i + 6];
                //      string temptod1kwh = tod1kwh[i];
                //      string temptod2kwh = tod2kwh[i];
                //      string temptod1kwhh1 = tod1kwh[i + 1];
                //      string temptod2kwhh1 = tod2kwh[i + 1];
                //      string temptod1kwhh2 = tod1kwh[i + 2];
                //      string temptod2kwhh2 = tod2kwh[i + 2];
                //      string temptod1kwhh3 = tod1kwh[i + 3];
                //      string temptod2kwhh3 = tod2kwh[i + 3];
                //      string temptod1kwhh4 = tod1kwh[i + 4];
                //      string temptod2kwhh4 = tod2kwh[i + 4];
                //      string temptod1kwhh5 = tod1kwh[i + 5];
                //      string temptod2kwhh5 = tod2kwh[i + 5];
                //      string temptod1kwhh6 = tod1kwh[i + 6];
                //      string temptod2kwhh6 = tod2kwh[i + 6];
                //      //Tempmd.InnerText = "";
                //string tempmd_prsnt = md[i];
                //   int h = md[0].Length-17;

                string[] hh12 = new string[0];

                string prntdate = "";
                hh12 = md[0].Split(',');
                if (hh12[1] != "00/00/00 00:00:00")
                {
                    prntdate = hh12[1];
                }
                else
                {
                    prntdate = "00/00/00 00:00:00";
                }

                // string prntdate = md[0].Substring(h, 8) + "" + "00:00";
                //   string h1kwhmdtime = md[i+1].Substring(h, 14);
                //   string dateh1 = md[i + 1].Substring(h, 8)+""+"00:00";
                //   string h1md = md[i+1].Substring(0, h);
                ////   Tempmd_H1.InnerText = md[i + 1];
                //   string h2kwhmdtime = md[i + 2].Substring(h, 14);
                //   string h2md = md[i + 2].Substring(0, h);
                //   string dateh2 = md[i + 2].Substring(h, 8) + "" + "00:00";
                //   string h3kwhmdtime = md[i + 3].Substring(h, 14);
                //   string h3md = md[i + 3].Substring(0, h);
                //   string dateh3 = md[i + 3].Substring(h, 8) + "" + "00:00";
                //   string h4kwhmdtime = md[i + 4].Substring(h, 14);
                //   string h4md = md[i + 4].Substring(0, h);
                //   string dateh4 = md[i + 4].Substring(h, 8) + "" + "00:00";
                //   string h5kwhmdtime = md[i + 5].Substring(h, 14);
                //   string h5md = md[i + 5].Substring(0, h);
                //   string dateh5 = md[i + 5].Substring(h, 8) + "" + "00:00";
                //   string h6kwhmdtime = md[i + 6].Substring(h, 14);
                //   string h6md = md[i + 6].Substring(0, h);
                //   string dateh6 = md[i + 6].Substring(h, 8) + "" + "00:00";
                //  // Tempmd_H2.InnerText = md[i + 2];
                //   //Tempmd_H3.InnerText = md[i + 3];
                //   //Tempmd_H4.InnerText = md[i + 4];
                //   //Tempmd_H5.InnerText = md[i + 5];
                //   //Tempmd_H6.InnerText = md[i + 6];
                //   string temptod1mdtime = tod1md[i].Substring(h,14);
                //   string temptod1md = tod1md[i].Substring(0, h);
                //   string temptod2mdtime = tod2md[i].Substring(h, 14);
                //   string temptod2md = tod2md[i].Substring(0, h);
                //   string temptod1mdtimeh1 = tod1md[i+1].Substring(h, 14);
                //   string temptod1mdh1 = tod1md[i+1].Substring(0, h);
                //   string temptod2mdtimeh1 = tod2md[i+1].Substring(h, 14);
                //   string temptod2mdh1 = tod2md[i+1].Substring(0, h);
                //   string temptod1mdtimeh2 = tod1md[i + 2].Substring(h, 14);
                //   string temptod1mdh2 = tod1md[i + 2].Substring(0, h);
                //   string temptod2mdtimeh2 = tod2md[i + 2].Substring(h, 14);
                //   string temptod2mdh2 = tod2md[i + 2].Substring(0, h);
                //   string temptod1mdtimeh3 = tod1md[i + 3].Substring(h, 14);
                //   string temptod1mdh3 = tod1md[i + 3].Substring(0, h);
                //   string temptod2mdtimeh3 = tod2md[i + 3].Substring(h, 14);
                //   string temptod2mdh3 = tod2md[i + 3].Substring(0, h);
                //   string temptod1mdtimeh4 = tod1md[i + 4].Substring(h, 14);
                //   string temptod1mdh4 = tod1md[i + 4].Substring(0, h);
                //   string temptod2mdtimeh4 = tod2md[i + 4].Substring(h, 14);
                //   string temptod2mdh4 = tod2md[i + 4].Substring(0, h);
                //   string temptod1mdtimeh5 = tod1md[i + 5].Substring(h, 14);
                //   string temptod1mdh5 = tod1md[i + 5].Substring(0, h);
                //   string temptod2mdtimeh5 = tod2md[i +5].Substring(h, 14);
                //   string temptod2mdh5 = tod2md[i + 5].Substring(0, h);
                //   string temptod1mdtimeh6 = tod1md[i + 6].Substring(h, 14);
                //   string temptod1mdh6 = tod1md[i + 6].Substring(0, h);
                //   string temptod2mdtimeh6 = tod2md[i + 6].Substring(h, 14);
                //   string temptod2mdh6 = tod2md[i + 6].Substring(0, h);

                i = i + 7;

                if (event_type.Length != 0)
                {
                    Tempevent_type.InnerText = event_type[j];
                }
                else
                {
                    Tempevent_type.InnerText = " ";
                }
                if (neu_occur.Length != 0)
                {
                    Tempneu_occur.InnerText = neu_occur[j];
                }
                else
                {
                    Tempneu_occur.InnerText = " ";
                }
                if (neu_restore.Length != 0)
                {
                    Tempneu_restore.InnerText = neu_restore[j];
                }
                else
                {
                    Tempneu_restore.InnerText = " ";
                }
                if (rev_occur.Length != 0)
                {
                    Temprev_occur.InnerText = rev_occur[j];
                }
                else
                {
                    Temprev_occur.InnerText = " ";
                }
                if (rev_restore.Length != 0)
                {
                    Temprev_restore.InnerText = rev_restore[j];
                }
                else
                {
                    Temprev_restore.InnerText = " ";
                }
                if (earth_occur.Length != 0)
                {
                    Tempearth_occur.InnerText = earth_occur[j];
                }
                else
                {
                    Tempearth_occur.InnerText = " ";
                }
                if (earth_restore.Length != 0)
                {
                    Tempearth_restore.InnerText = earth_restore[j];
                }
                else
                {
                    Tempearth_restore.InnerText = " ";
                }
                if (reading_dttime.Length != 0)
                {
                    Tempreading_dttime.InnerText = reading_dttime[j];
                }
                else
                {
                    Tempreading_dttime.InnerText = " ";
                }
                Tempreporting_dttime.InnerText = System.DateTime.Now.ToString();

                //Construct the document
                //  root.AppendChild(Meter2);

                root.AppendChild(Meter);
                root1.AppendChild(Meter);
                XmlAttribute attributerr = xml_doc.CreateAttribute("CODE");
                attributerr.Value = "1";
                root1.Attributes.Append(attributerr);
                Meter.AppendChild(coment);
                Meter.AppendChild(Meter2);
                Meter2.AppendChild(Tempmtrno);
                Meter2.AppendChild(TempmtrRTC);

                Meter2.AppendChild(TPcDownloadingDate);
                Meter2.AppendChild(TMRIID);
                Meter2.AppendChild(TMRIRTC);
                Meter2.AppendChild(type);
                Meter2.AppendChild(type1);
                XmlAttribute attribute1 = xml_doc.CreateAttribute("NAME");
                attribute1.Value = mtrname[j]; ;
                mfdeatils.Attributes.Append(attribute1);
                XmlAttribute attribute = xml_doc.CreateAttribute("CODE");
                attribute.Value = "";
                mfdeatils.Attributes.Append(attribute);


                Meter2.AppendChild(mfdeatils);
                Meter.AppendChild(Meter2);


                XmlAttribute attributecu2r = xml_doc.CreateAttribute("UNIT");
                attributecu2r.Value = "A";
                TInstantaneousCurrentR.Attributes.Append(attributecu2r);
                XmlAttribute attributecur = xml_doc.CreateAttribute("VALUE");
                attributecur.Value = InstantaneousCurrentR[j];
                TInstantaneousCurrentR.Attributes.Append(attributecur);
                XmlAttribute attributecu1r = xml_doc.CreateAttribute("CODE");
                attributecu1r.Value = "P1-1-1-1-0";
                TInstantaneousCurrentR.Attributes.Append(attributecu1r);
                Meter21.AppendChild(TInstantaneousCurrentR);
                ////ycurr/
                XmlAttribute attributecu2y = xml_doc.CreateAttribute("UNIT");
                attributecu2y.Value = "A";
                TInstantaneousCurrentY.Attributes.Append(attributecu2y);
                XmlAttribute attributecuy = xml_doc.CreateAttribute("VALUE");
                attributecuy.Value = InstantaneousCurrentY[j];
                TInstantaneousCurrentY.Attributes.Append(attributecuy);
                XmlAttribute attributecu1y = xml_doc.CreateAttribute("CODE");
                attributecu1y.Value = "P1-2-1-1-0";
                TInstantaneousCurrentY.Attributes.Append(attributecu1y);
                Meter21.AppendChild(TInstantaneousCurrentY);
                ///b
                XmlAttribute attributecu2b = xml_doc.CreateAttribute("UNIT");
                attributecu2b.Value = "A";
                TInstantaneousCurrentB.Attributes.Append(attributecu2b);
                XmlAttribute attributecub = xml_doc.CreateAttribute("VALUE");
                attributecub.Value = InstantaneousCurrentB[j];
                TInstantaneousCurrentB.Attributes.Append(attributecub);
                XmlAttribute attributecu1b = xml_doc.CreateAttribute("CODE");
                attributecu1b.Value = "P1-3-1-1-0";
                TInstantaneousCurrentB.Attributes.Append(attributecu1b);
                Meter21.AppendChild(TInstantaneousCurrentB);
                /////rvolkt//
                XmlAttribute attributev2r = xml_doc.CreateAttribute("UNIT");
                attributev2r.Value = "V";
                TInstantaneousVoltageR.Attributes.Append(attributev2r);
                XmlAttribute attributevr = xml_doc.CreateAttribute("VALUE");
                attributevr.Value = InstantaneousVoltageR[j];
                TInstantaneousVoltageR.Attributes.Append(attributevr);
                XmlAttribute attributev1r = xml_doc.CreateAttribute("CODE");
                attributev1r.Value = "P2-1-1-1-0";
                TInstantaneousVoltageR.Attributes.Append(attributev1r);
                Meter21.AppendChild(TInstantaneousVoltageR);
                ///yvolt//
                XmlAttribute attributev2y = xml_doc.CreateAttribute("UNIT");
                attributev2y.Value = "V";
                TInstantaneousVoltageY.Attributes.Append(attributev2y);
                XmlAttribute attributevy = xml_doc.CreateAttribute("VALUE");
                attributevy.Value = InstantaneousVoltageY[j];
                TInstantaneousVoltageY.Attributes.Append(attributevy);
                XmlAttribute attributev1y = xml_doc.CreateAttribute("CODE");
                attributev1y.Value = "P2-2-1-1-0";
                TInstantaneousVoltageY.Attributes.Append(attributev1y);
                Meter21.AppendChild(TInstantaneousVoltageY);
                ///bvolt
                XmlAttribute attributev2b = xml_doc.CreateAttribute("UNIT");
                attributev2b.Value = "V";
                TInstantaneousVoltageB.Attributes.Append(attributev2b);
                XmlAttribute attributevb = xml_doc.CreateAttribute("VALUE");
                attributevb.Value = InstantaneousVoltageB[j];
                TInstantaneousVoltageB.Attributes.Append(attributevb);
                XmlAttribute attributev1b = xml_doc.CreateAttribute("CODE");
                attributev1b.Value = "P2-3-1-1-0";
                TInstantaneousVoltageB.Attributes.Append(attributev1b);
                Meter21.AppendChild(TInstantaneousVoltageB);

                XmlAttribute attributev2 = xml_doc.CreateAttribute("UNIT");
                attributev2.Value = "V";
                TInstantaneousVoltage.Attributes.Append(attributev2);
                XmlAttribute attributev = xml_doc.CreateAttribute("VALUE");
                attributev.Value = InstantaneousVoltage[j];
                TInstantaneousVoltage.Attributes.Append(attributev);
                XmlAttribute attributev1 = xml_doc.CreateAttribute("CODE");
                attributev1.Value = "P2-3-1-1-0";
                TInstantaneousVoltage.Attributes.Append(attributev1);
                Meter21.AppendChild(TInstantaneousVoltage);

                XmlAttribute attributecu2 = xml_doc.CreateAttribute("UNIT");
                attributecu2.Value = "A";
                TInstantaneousCurrent.Attributes.Append(attributecu2);
                XmlAttribute attributecu = xml_doc.CreateAttribute("VALUE");
                attributecu.Value = InstantaneousCurrent[j];
                TInstantaneousCurrent.Attributes.Append(attributecu);
                XmlAttribute attributecu1 = xml_doc.CreateAttribute("CODE");
                attributecu1.Value = "P1-1-1-1-0";
                TInstantaneousCurrent.Attributes.Append(attributecu1);
                Meter21.AppendChild(TInstantaneousCurrent);

                XmlAttribute attributepf2 = xml_doc.CreateAttribute("UNIT");
                attributepf2.Value = "";
                TInstantaneousPowerFactor.Attributes.Append(attributepf2);
                XmlAttribute attributepf = xml_doc.CreateAttribute("VALUE");
                attributepf.Value = InstantaneousPowerFactor[j];
                TInstantaneousPowerFactor.Attributes.Append(attributepf);
                XmlAttribute attributepf1 = xml_doc.CreateAttribute("CODE");
                attributepf1.Value = "P4-1-1-1-0";
                TInstantaneousPowerFactor.Attributes.Append(attributepf1);
                Meter21.AppendChild(TInstantaneousPowerFactor);
                XmlAttribute attributel2 = xml_doc.CreateAttribute("UNIT");
                attributel2.Value = "";
                TInstantaneousLoad.Attributes.Append(attributel2);
                XmlAttribute attributel = xml_doc.CreateAttribute("VALUE");
                attributel.Value = InstantaneousLoad[j];
                TInstantaneousLoad.Attributes.Append(attributel);
                XmlAttribute attributel1 = xml_doc.CreateAttribute("CODE");
                attributel1.Value = "P5-1-1-1-0";
                TInstantaneousLoad.Attributes.Append(attributel1);
                Meter21.AppendChild(TInstantaneousLoad);
                XmlAttribute attributekw = xml_doc.CreateAttribute("UNIT");
                attributekw.Value = "k";
                TInstantaneouskwh.Attributes.Append(attributekw);
                XmlAttribute attributekw1 = xml_doc.CreateAttribute("VALUE");
                attributekw1.Value = instkwh[j];
                TInstantaneouskwh.Attributes.Append(attributekw1);
                XmlAttribute attributekw2 = xml_doc.CreateAttribute("CODE");
                attributekw2.Value = "P7-2-1-1-0";
                TInstantaneouskwh.Attributes.Append(attributekw2);
                Meter21.AppendChild(TInstantaneouskwh);
                XmlAttribute attributefrq = xml_doc.CreateAttribute("UNIT");
                attributefrq.Value = "Hz";
                TInstantaneousfreq.Attributes.Append(attributefrq);
                XmlAttribute attributefrq1 = xml_doc.CreateAttribute("VALUE");
                attributefrq1.Value = frq[j];
                TInstantaneousfreq.Attributes.Append(attributefrq1);
                XmlAttribute attributefrq2 = xml_doc.CreateAttribute("CODE");
                attributefrq2.Value = "P9-1-0-0-0";
                TInstantaneousfreq.Attributes.Append(attributefrq2);
                Meter21.AppendChild(TInstantaneousfreq);
                Meter.AppendChild(Meter21);
                //if(Tempkwh_prsnt!="0.00")
                ///d3-00
                XmlAttribute attributert = xml_doc.CreateAttribute("DATETIME");
                attributert.Value = RTC[j];
                prsntrtc.Attributes.Append(attributert);
                XmlAttribute attribute1rt = xml_doc.CreateAttribute("MECHANSIM");
                attribute1rt.Value = "";
                prsntrtc.Attributes.Append(attribute1rt);
                //Meter31.AppendChild(prsntrtc);
                Meter31.AppendChild(prsntrtc);
                XmlAttribute attributert2 = xml_doc.CreateAttribute("DATETIME");
                attributert2.Value = prntdate;
                prsntrtc2.Attributes.Append(attributert2);
                XmlAttribute attribute1rt2 = xml_doc.CreateAttribute("MECHANSIM");
                attribute1rt2.Value = "AUTO";
                prsntrtc2.Attributes.Append(attribute1rt2);
                prsntrtc.AppendChild(prsntrtc2);
                ///d3-00///
                ///presntkwh///
                ///
                XmlAttribute attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                attributeprkwh2.Value = "P7-1-5-0-0";
                Tempkwh_prsnt.Attributes.Append(attributeprkwh2);
                XmlAttribute attributeprkwh = xml_doc.CreateAttribute("UNIT");
                attributeprkwh.Value = "k";
                Tempkwh_prsnt.Attributes.Append(attributeprkwh);
                XmlAttribute attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                //  attributeprkwh1.Value = tempkwh ;
                if (kwh.Length > 0 && kwh[0] != "")
                {
                    attributeprkwh1.Value = kwh[0];
                }
                else
                {
                    attributeprkwh1.Value = "0.00";
                }
                Tempkwh_prsnt.Attributes.Append(attributeprkwh1);
                prsntrtc.AppendChild(Tempkwh_prsnt);
                ///tod1kwh///
                XmlAttribute attributeprkwhtod121 = xml_doc.CreateAttribute("TOD");
                attributeprkwhtod121.Value = "1";
                Temptod1kwh_prsnt.Attributes.Append(attributeprkwhtod121);
                XmlAttribute attributeprkwhtod12 = xml_doc.CreateAttribute("PARAMCODE");
                attributeprkwhtod12.Value = "P7-1-18-0-0";
                Temptod1kwh_prsnt.Attributes.Append(attributeprkwhtod12);
                XmlAttribute attributeprkwhtod1 = xml_doc.CreateAttribute("UNIT");
                attributeprkwhtod1.Value = "k";
                Temptod1kwh_prsnt.Attributes.Append(attributeprkwhtod1);
                XmlAttribute attributeprkwhtod11 = xml_doc.CreateAttribute("VALUE");
                //  attributeprkwhtod11.Value = temptod1kwh;
                if (tod1kwh[0].Length > 0 && tod1kwh[0] != "")
                {
                    attributeprkwhtod11.Value = tod1kwh[0];
                }
                else
                {
                    attributeprkwhtod11.Value = "0.00";
                }
                Temptod1kwh_prsnt.Attributes.Append(attributeprkwhtod11);
                prsntrtc.AppendChild(Temptod1kwh_prsnt);
                //tod2kwh////
                XmlAttribute attributeprkwhtod221 = xml_doc.CreateAttribute("TOD");
                attributeprkwhtod221.Value = "2";
                Temptod2kwh_prsnt.Attributes.Append(attributeprkwhtod221);
                XmlAttribute attributeprkwhtod22 = xml_doc.CreateAttribute("PARAMCODE");
                attributeprkwhtod22.Value = "P7-1-19-0-0";
                Temptod2kwh_prsnt.Attributes.Append(attributeprkwhtod22);
                XmlAttribute attributeprkwhtod2 = xml_doc.CreateAttribute("UNIT");
                attributeprkwhtod2.Value = "k";
                Temptod2kwh_prsnt.Attributes.Append(attributeprkwhtod2);
                XmlAttribute attributeprkwhtod21 = xml_doc.CreateAttribute("VALUE");
                // attributeprkwhtod21.Value = temptod2kwh;
                if (tod2kwh[0].Length > 0 && tod2kwh[0] != "")
                {
                    attributeprkwhtod21.Value = tod2kwh[0];
                }
                else
                {
                    attributeprkwhtod21.Value = "0.00";
                }
                Temptod2kwh_prsnt.Attributes.Append(attributeprkwhtod21);
                prsntrtc.AppendChild(Temptod2kwh_prsnt);
                ///tod3kwh///
                XmlAttribute attributeprkwhtod321 = xml_doc.CreateAttribute("TOD");
                attributeprkwhtod321.Value = "3";
                Temptod3kwh_prsnt.Attributes.Append(attributeprkwhtod321);
                XmlAttribute attributeprkwhtod32 = xml_doc.CreateAttribute("PARAMCODE");
                attributeprkwhtod32.Value = "P7-1-19-0-0";
                Temptod3kwh_prsnt.Attributes.Append(attributeprkwhtod32);
                XmlAttribute attributeprkwhtod3 = xml_doc.CreateAttribute("UNIT");
                attributeprkwhtod3.Value = "k";
                Temptod3kwh_prsnt.Attributes.Append(attributeprkwhtod3);
                XmlAttribute attributeprkwhtod31 = xml_doc.CreateAttribute("VALUE");
                // attributeprkwhtod21.Value = temptod2kwh;
                if (tod3kwh[0].Length > 0 && tod3kwh[0] != "")
                {
                    attributeprkwhtod31.Value = tod3kwh[0];
                }
                else
                {
                    attributeprkwhtod31.Value = "0.00";
                }
                Temptod3kwh_prsnt.Attributes.Append(attributeprkwhtod31);
                prsntrtc.AppendChild(Temptod3kwh_prsnt);
                ///tod4kwh///
                XmlAttribute attributeprkwhtod421 = xml_doc.CreateAttribute("TOD");
                attributeprkwhtod421.Value = "4";
                Temptod4kwh_prsnt.Attributes.Append(attributeprkwhtod421);
                XmlAttribute attributeprkwhtod42 = xml_doc.CreateAttribute("PARAMCODE");
                attributeprkwhtod42.Value = "P7-1-19-0-0";
                Temptod4kwh_prsnt.Attributes.Append(attributeprkwhtod42);
                XmlAttribute attributeprkwhtod4 = xml_doc.CreateAttribute("UNIT");
                attributeprkwhtod4.Value = "k";
                Temptod4kwh_prsnt.Attributes.Append(attributeprkwhtod4);
                XmlAttribute attributeprkwhtod41 = xml_doc.CreateAttribute("VALUE");
                // attributeprkwhtod21.Value = temptod2kwh;
                if (tod4kwh[0].Length > 0 && tod4kwh[0] != "")
                {
                    attributeprkwhtod41.Value = tod4kwh[0];
                }
                else
                {
                    attributeprkwhtod41.Value = "0.00";
                }
                Temptod4kwh_prsnt.Attributes.Append(attributeprkwhtod41);
                prsntrtc.AppendChild(Temptod4kwh_prsnt);
                ////tod5kwh//
                XmlAttribute attributeprkwhtod521 = xml_doc.CreateAttribute("TOD");
                attributeprkwhtod521.Value = "5";
                Temptod5kwh_prsnt.Attributes.Append(attributeprkwhtod521);
                XmlAttribute attributeprkwhtod52 = xml_doc.CreateAttribute("PARAMCODE");
                attributeprkwhtod52.Value = "P7-1-19-0-0";
                Temptod5kwh_prsnt.Attributes.Append(attributeprkwhtod52);
                XmlAttribute attributeprkwhtod5 = xml_doc.CreateAttribute("UNIT");
                attributeprkwhtod5.Value = "k";
                Temptod5kwh_prsnt.Attributes.Append(attributeprkwhtod5);
                XmlAttribute attributeprkwhtod51 = xml_doc.CreateAttribute("VALUE");
                // attributeprkwhtod21.Value = temptod2kwh;
                if (tod5kwh.Length > 0 && tod5kwh[0] != "")
                {
                    attributeprkwhtod51.Value = tod5kwh[0];
                }
                else
                {
                    attributeprkwhtod51.Value = "0.00";
                }
                Temptod5kwh_prsnt.Attributes.Append(attributeprkwhtod51);
                prsntrtc.AppendChild(Temptod5kwh_prsnt);
                //tod6kwh//
                XmlAttribute attributeprkwhtod621 = xml_doc.CreateAttribute("TOD");
                attributeprkwhtod621.Value = "6";
                Temptod6kwh_prsnt.Attributes.Append(attributeprkwhtod621);
                XmlAttribute attributeprkwhtod62 = xml_doc.CreateAttribute("PARAMCODE");
                attributeprkwhtod62.Value = "P7-1-19-0-0";
                Temptod6kwh_prsnt.Attributes.Append(attributeprkwhtod62);
                XmlAttribute attributeprkwhtod6 = xml_doc.CreateAttribute("UNIT");
                attributeprkwhtod6.Value = "k";
                Temptod6kwh_prsnt.Attributes.Append(attributeprkwhtod6);
                XmlAttribute attributeprkwhtod61 = xml_doc.CreateAttribute("VALUE");
                // attributeprkwhtod21.Value = temptod2kwh;
                if (tod6kwh.Length > 0 && tod6kwh[0] != "")
                {
                    attributeprkwhtod61.Value = tod6kwh[0];
                }
                else
                {
                    attributeprkwhtod61.Value = "0.00";
                }
                Temptod6kwh_prsnt.Attributes.Append(attributeprkwhtod61);
                prsntrtc.AppendChild(Temptod6kwh_prsnt);
                ////prsmd////
                XmlAttribute attributeprmdd2 = xml_doc.CreateAttribute("OCCDATE");
                string[] hh1 = new string[0];


                hh1 = md[0].Split(',');
                if (hh1[1] != "00/00/00 00:00:00")
                {
                    attributeprmdd2.Value = hh1[1];
                }
                else
                {
                    attributeprmdd2.Value = "00/00/00 00:00:00";
                }
                Tempmd_prsnt.Attributes.Append(attributeprmdd2);
                XmlAttribute attributeprmd2 = xml_doc.CreateAttribute("PARAMCODE");
                attributeprmd2.Value = "P7-4-6-18-0";
                Tempmd_prsnt.Attributes.Append(attributeprmd2);
                XmlAttribute attributeprmd = xml_doc.CreateAttribute("UNIT");
                attributeprmd.Value = "k";
                Tempmd_prsnt.Attributes.Append(attributeprmd);
                XmlAttribute attributeprmd1 = xml_doc.CreateAttribute("VALUE");
                // attributeprmd1.Value = prsmd;
                hh1 = new string[0];


                hh1 = md[0].Split(',');
                if (md[0] != "")
                //  if (md[0].Substring(0, h).Length > 0 && md[0].Substring(0, h) != "")
                {
                    attributeprmd1.Value = md[0];
                }
                else
                {
                    attributeprmd1.Value = "0";
                }
                Tempmd_prsnt.Attributes.Append(attributeprmd1);
                prsntrtc.AppendChild(Tempmd_prsnt);
                ///tod1md///
                XmlAttribute attributetod1mdd2 = xml_doc.CreateAttribute("OCCDATE");
                hh1 = new string[0];


                hh1 = tod1md[0].Split(',');
                if (hh1[1] != "00/00/00 00:00:00")
                {
                    attributetod1mdd2.Value = hh1[1];
                }
                else
                {
                    attributetod1mdd2.Value = "00/00/00 00:00:00";
                }
                Temptod1md_prsnt.Attributes.Append(attributetod1mdd2);
                XmlAttribute attributeprmdtod121 = xml_doc.CreateAttribute("TOD");
                attributeprmdtod121.Value = "1";
                Temptod1md_prsnt.Attributes.Append(attributeprmdtod121);
                XmlAttribute attributetod1mdd21 = xml_doc.CreateAttribute("PARAMCODE");
                attributetod1mdd21.Value = "P7-4-6-18-0";
                Temptod1md_prsnt.Attributes.Append(attributetod1mdd21);
                XmlAttribute attributetod1mdd = xml_doc.CreateAttribute("UNIT");
                attributetod1mdd.Value = "k";
                Temptod1md_prsnt.Attributes.Append(attributetod1mdd);
                XmlAttribute attributetod1mdd1 = xml_doc.CreateAttribute("VALUE");
                //  attributetod1mdd1.Value = temptod1md;
                hh1 = new string[0];


                hh1 = tod1md[0].Split(',');
                if (hh1[0] != "")
                {
                    attributetod1mdd1.Value = hh1[0];
                }
                else
                {
                    attributetod1mdd1.Value = "0";
                }
                Temptod1md_prsnt.Attributes.Append(attributetod1mdd1);
                prsntrtc.AppendChild(Temptod1md_prsnt);
                ////tod2md
                XmlAttribute attributetod2mdd2 = xml_doc.CreateAttribute("OCCDATE");
                hh1 = new string[0];


                hh1 = tod2md[0].Split(',');
                if (hh1[1] != "00/00/00 00:00:00")
                {
                    attributetod2mdd2.Value = hh1[1];
                }
                else
                {
                    attributetod2mdd2.Value = "00/00/00 00:00:00";
                }

                Temptod2md_prsnt.Attributes.Append(attributetod2mdd2);
                XmlAttribute attributeprmdtod221 = xml_doc.CreateAttribute("TOD");
                attributeprmdtod221.Value = "2";
                Temptod2md_prsnt.Attributes.Append(attributeprmdtod221);
                XmlAttribute attributetod2mdd21 = xml_doc.CreateAttribute("PARAMCODE");
                attributetod2mdd21.Value = "P7-4-6-18-0";
                Temptod2md_prsnt.Attributes.Append(attributetod2mdd21);
                XmlAttribute attributetod2mdd = xml_doc.CreateAttribute("UNIT");
                attributetod2mdd.Value = "k";
                Temptod2md_prsnt.Attributes.Append(attributetod2mdd);
                XmlAttribute attributetod2mdd1 = xml_doc.CreateAttribute("VALUE");
                //   attributetod2mdd1.Value = temptod2md;
                hh1 = new string[0];


                hh1 = tod2md[0].Split(',');
                if (hh1[0] != "")
                {
                    attributetod2mdd1.Value = hh1[0];
                }
                else
                {
                    attributetod2mdd1.Value = "0";
                }

                Temptod2md_prsnt.Attributes.Append(attributetod2mdd1);
                prsntrtc.AppendChild(Temptod2md_prsnt);
                ///tod3md//
                XmlAttribute attributetod3mdd2 = xml_doc.CreateAttribute("OCCDATE");
                hh1 = new string[0];


                hh1 = tod3md[0].Split(',');
                if (hh1[1] != "00/00/00 00:00:00")
                {
                    attributetod3mdd2.Value = hh1[1];
                }
                else
                {
                    attributetod3mdd2.Value = "00/00/00 00:00:00";
                }

                Temptod3md_prsnt.Attributes.Append(attributetod3mdd2);
                XmlAttribute attributeprmdtod321 = xml_doc.CreateAttribute("TOD");
                attributeprmdtod321.Value = "3";
                Temptod3md_prsnt.Attributes.Append(attributeprmdtod321);
                XmlAttribute attributetod3mdd21 = xml_doc.CreateAttribute("PARAMCODE");
                attributetod3mdd21.Value = "P7-4-6-18-0";
                Temptod3md_prsnt.Attributes.Append(attributetod3mdd21);
                XmlAttribute attributetod3mdd = xml_doc.CreateAttribute("UNIT");
                attributetod3mdd.Value = "k";
                Temptod3md_prsnt.Attributes.Append(attributetod3mdd);
                XmlAttribute attributetod3mdd1 = xml_doc.CreateAttribute("VALUE");
                //   attributetod2mdd1.Value = temptod2md;
                hh1 = new string[0];


                hh1 = tod3md[0].Split(',');
                if (hh1[0] != "")
                {
                    attributetod3mdd1.Value = hh1[0];
                }
                else
                {
                    attributetod3mdd1.Value = "0";
                }

                Temptod3md_prsnt.Attributes.Append(attributetod3mdd1);
                prsntrtc.AppendChild(Temptod3md_prsnt);
                ///tod4md
                attributetod3mdd2 = xml_doc.CreateAttribute("OCCDATE");
                hh1 = new string[0];


                hh1 = tod4md[0].Split(',');
                if (hh1[1] != "00/00/00 00:00:00")
                {
                    attributetod3mdd2.Value = hh1[1];
                }
                else
                {
                    attributetod3mdd2.Value = "00/00/00 00:00:00";
                }

                Temptod4md_prsnt.Attributes.Append(attributetod3mdd2);
                attributeprmdtod321 = xml_doc.CreateAttribute("TOD");
                attributeprmdtod321.Value = "4";
                Temptod4md_prsnt.Attributes.Append(attributeprmdtod321);
                attributetod3mdd21 = xml_doc.CreateAttribute("PARAMCODE");
                attributetod3mdd21.Value = "P7-4-6-18-0";
                Temptod4md_prsnt.Attributes.Append(attributetod3mdd21);
                attributetod3mdd = xml_doc.CreateAttribute("UNIT");
                attributetod3mdd.Value = "k";
                Temptod4md_prsnt.Attributes.Append(attributetod3mdd);
                attributetod3mdd1 = xml_doc.CreateAttribute("VALUE");
                //   attributetod2mdd1.Value = temptod2md;
                hh1 = new string[0];


                hh1 = tod4md[0].Split(',');
                if (hh1[0] != "")
                {
                    attributetod3mdd1.Value = hh1[0];
                }
                else
                {
                    attributetod3mdd1.Value = "0";
                }

                Temptod4md_prsnt.Attributes.Append(attributetod3mdd1);
                prsntrtc.AppendChild(Temptod4md_prsnt);
                ///tod5md////
                attributetod3mdd2 = xml_doc.CreateAttribute("OCCDATE");
                hh1 = new string[0];


                hh1 = tod5md[0].Split(',');
                if (hh1[1] != "00/00/00 00:00:00")
                {
                    attributetod3mdd2.Value = hh1[1];
                }
                else
                {
                    attributetod3mdd2.Value = "00/00/00 00:00:00";
                }

                Temptod5md_prsnt.Attributes.Append(attributetod3mdd2);
                attributeprmdtod321 = xml_doc.CreateAttribute("TOD");
                attributeprmdtod321.Value = "5";
                Temptod5md_prsnt.Attributes.Append(attributeprmdtod321);
                attributetod3mdd21 = xml_doc.CreateAttribute("PARAMCODE");
                attributetod3mdd21.Value = "P7-4-6-18-0";
                Temptod5md_prsnt.Attributes.Append(attributetod3mdd21);
                attributetod3mdd = xml_doc.CreateAttribute("UNIT");
                attributetod3mdd.Value = "k";
                Temptod5md_prsnt.Attributes.Append(attributetod3mdd);
                attributetod3mdd1 = xml_doc.CreateAttribute("VALUE");
                //   attributetod2mdd1.Value = temptod2md;
                hh1 = new string[0];


                hh1 = tod5md[0].Split(',');
                if (hh1[0] != "")
                {
                    attributetod3mdd1.Value = hh1[0];
                }
                else
                {
                    attributetod3mdd1.Value = "0";
                }

                Temptod5md_prsnt.Attributes.Append(attributetod3mdd1);
                prsntrtc.AppendChild(Temptod5md_prsnt);
                ///tod6md
                attributetod3mdd2 = xml_doc.CreateAttribute("OCCDATE");
                hh1 = new string[0];


                hh1 = tod6md[0].Split(',');
                if (hh1[1] != "00/00/00 00:00:00")
                {
                    attributetod3mdd2.Value = hh1[1];
                }
                else
                {
                    attributetod3mdd2.Value = "00/00/00 00:00:00";
                }

                Temptod6md_prsnt.Attributes.Append(attributetod3mdd2);
                attributeprmdtod321 = xml_doc.CreateAttribute("TOD");
                attributeprmdtod321.Value = "6";
                Temptod6md_prsnt.Attributes.Append(attributeprmdtod321);
                attributetod3mdd21 = xml_doc.CreateAttribute("PARAMCODE");
                attributetod3mdd21.Value = "P7-4-6-18-0";
                Temptod6md_prsnt.Attributes.Append(attributetod3mdd21);
                attributetod3mdd = xml_doc.CreateAttribute("UNIT");
                attributetod3mdd.Value = "k";
                Temptod6md_prsnt.Attributes.Append(attributetod3mdd);
                attributetod3mdd1 = xml_doc.CreateAttribute("VALUE");
                //   attributetod2mdd1.Value = temptod2md;
                hh1 = new string[0];


                hh1 = tod6md[0].Split(',');
                if (hh1[0] != "")
                {
                    attributetod3mdd1.Value = hh1[0];
                }
                else
                {
                    attributetod3mdd1.Value = "0";
                }

                Temptod6md_prsnt.Attributes.Append(attributetod3mdd1);
                prsntrtc.AppendChild(Temptod6md_prsnt);
                ///d3-01
                if (md.Length > 1 && md[1] != "")
                {

                    attributert = xml_doc.CreateAttribute("DATETIME");
                    hh1 = new string[0];


                    hh1 = md[0].Split(',');
                    if (hh1[1] != "00/00/00 00:00:00")
                    {
                        attributert.Value = hh1[1];
                    }
                    else
                    {
                        attributert.Value = "00/00/00 00:00:00";
                    }
                    //  attributert.Value = md[0].Substring(h,8)+"00:00";
                    h1rtc.Attributes.Append(attributert);
                    attribute1rt = xml_doc.CreateAttribute("MECHANSIM");
                    attribute1rt.Value = "AUTO";
                    h1rtc.Attributes.Append(attribute1rt);
                    //Meter31.AppendChild(prsntrtc);
                    Meter31.AppendChild(h1rtc);
                    attributert2 = xml_doc.CreateAttribute("DATETIME");
                    hh1 = new string[0];


                    hh1 = md[1].Split(',');
                    if (hh1[1] != "00/00/00 00:00:00")
                    {
                        attributert2.Value = hh1[1];
                    }
                    else
                    {
                        attributert2.Value = "00/00/00 00:00:00";
                    }
                    //   attributert2.Value = md[1].Substring(h, 8) + "00:00"; ;
                    h1rtc2.Attributes.Append(attributert2);
                    attribute1rt2 = xml_doc.CreateAttribute("MECHANSIM");
                    attribute1rt2.Value = "AUTO";
                    h1rtc2.Attributes.Append(attribute1rt2);
                    h1rtc.AppendChild(h1rtc2);

                    ///d3-01///
                    /// XmlAttribute attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                    attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                    attributeprkwh2.Value = "P7-1-5-0-0";
                    TempkWh_H1.Attributes.Append(attributeprkwh2);
                    attributeprkwh = xml_doc.CreateAttribute("UNIT");
                    attributeprkwh.Value = "k";
                    TempkWh_H1.Attributes.Append(attributeprkwh);
                    attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                    // attributeprkwh1.Value = tempkwhh1 ;
                    if (kwh[1].Length > 0 && kwh[1] != "")
                    {
                        attributeprkwh1.Value = kwh[1];
                    }
                    else
                    {
                        attributeprkwh1.Value = "0.00";
                    }
                    TempkWh_H1.Attributes.Append(attributeprkwh1);
                    h1rtc.AppendChild(TempkWh_H1);
                    ///tod1kwh
                    attributeprkwhtod121 = xml_doc.CreateAttribute("TOD");
                    attributeprkwhtod121.Value = "1";
                    Temptod1kwh_h1.Attributes.Append(attributeprkwhtod121);
                    attributeprkwhtod12 = xml_doc.CreateAttribute("PARAMCODE");
                    attributeprkwhtod12.Value = "P7-1-18-0-0";
                    Temptod1kwh_h1.Attributes.Append(attributeprkwhtod12);
                    attributeprkwhtod1 = xml_doc.CreateAttribute("UNIT");
                    attributeprkwhtod1.Value = "k";
                    Temptod1kwh_h1.Attributes.Append(attributeprkwhtod1);
                    attributeprkwhtod11 = xml_doc.CreateAttribute("VALUE");
                    // attributeprkwhtod11.Value = temptod1kwhh1;
                    if (tod1kwh[1].Length > 0 && tod1kwh[1] != "")
                    {
                        attributeprkwhtod11.Value = tod1kwh[1];
                    }
                    else
                    {
                        attributeprkwhtod11.Value = "0.00";
                    }
                    Temptod1kwh_h1.Attributes.Append(attributeprkwhtod11);
                    h1rtc.AppendChild(Temptod1kwh_h1);
                    ///tod2kwh
                    attributeprkwhtod121 = xml_doc.CreateAttribute("TOD");
                    attributeprkwhtod121.Value = "2";
                    Temptod2kwh_h1.Attributes.Append(attributeprkwhtod121);
                    attributeprkwhtod12 = xml_doc.CreateAttribute("PARAMCODE");
                    attributeprkwhtod12.Value = "P7-1-18-0-0";
                    Temptod2kwh_h1.Attributes.Append(attributeprkwhtod12);
                    attributeprkwhtod1 = xml_doc.CreateAttribute("UNIT");
                    attributeprkwhtod1.Value = "k";
                    Temptod2kwh_h1.Attributes.Append(attributeprkwhtod1);
                    attributeprkwhtod11 = xml_doc.CreateAttribute("VALUE");
                    // attributeprkwhtod11.Value = temptod2kwhh1;
                    attributeprkwhtod11.Value = tod2kwh[1];
                    Temptod2kwh_h1.Attributes.Append(attributeprkwhtod11);
                    h1rtc.AppendChild(Temptod2kwh_h1);
                    ///tod3kwh
                    attributeprkwhtod121 = xml_doc.CreateAttribute("TOD");
                    attributeprkwhtod121.Value = "3";
                    Temptod3kwh_h1.Attributes.Append(attributeprkwhtod121);
                    attributeprkwhtod12 = xml_doc.CreateAttribute("PARAMCODE");
                    attributeprkwhtod12.Value = "P7-1-18-0-0";
                    Temptod3kwh_h1.Attributes.Append(attributeprkwhtod12);
                    attributeprkwhtod1 = xml_doc.CreateAttribute("UNIT");
                    attributeprkwhtod1.Value = "k";
                    Temptod3kwh_h1.Attributes.Append(attributeprkwhtod1);
                    attributeprkwhtod11 = xml_doc.CreateAttribute("VALUE");
                    // attributeprkwhtod11.Value = temptod1kwhh1;
                    if (tod3kwh[1].Length > 0 && tod3kwh[1] != "")
                    {
                        attributeprkwhtod11.Value = tod3kwh[1];
                    }
                    else
                    {
                        attributeprkwhtod11.Value = "0.00";
                    }
                    Temptod3kwh_h1.Attributes.Append(attributeprkwhtod11);
                    h1rtc.AppendChild(Temptod3kwh_h1);
                    ///tod4kwh
                    attributeprkwhtod121 = xml_doc.CreateAttribute("TOD");
                    attributeprkwhtod121.Value = "4";
                    Temptod4kwh_h1.Attributes.Append(attributeprkwhtod121);
                    attributeprkwhtod12 = xml_doc.CreateAttribute("PARAMCODE");
                    attributeprkwhtod12.Value = "P7-1-18-0-0";
                    Temptod4kwh_h1.Attributes.Append(attributeprkwhtod12);
                    attributeprkwhtod1 = xml_doc.CreateAttribute("UNIT");
                    attributeprkwhtod1.Value = "k";
                    Temptod4kwh_h1.Attributes.Append(attributeprkwhtod1);
                    attributeprkwhtod11 = xml_doc.CreateAttribute("VALUE");
                    // attributeprkwhtod11.Value = temptod2kwhh1;
                    if (tod4kwh[1].Length > 0 && tod4kwh[1] != "")
                    {
                        attributeprkwhtod11.Value = tod4kwh[1];
                    }
                    else
                    {
                        attributeprkwhtod11.Value = "0.00";
                    }
                    Temptod4kwh_h1.Attributes.Append(attributeprkwhtod11);
                    h1rtc.AppendChild(Temptod4kwh_h1);
                    ///tod5kwh
                    attributeprkwhtod121 = xml_doc.CreateAttribute("TOD");
                    attributeprkwhtod121.Value = "5";
                    Temptod5kwh_h1.Attributes.Append(attributeprkwhtod121);
                    attributeprkwhtod12 = xml_doc.CreateAttribute("PARAMCODE");
                    attributeprkwhtod12.Value = "P7-1-18-0-0";
                    Temptod5kwh_h1.Attributes.Append(attributeprkwhtod12);
                    attributeprkwhtod1 = xml_doc.CreateAttribute("UNIT");
                    attributeprkwhtod1.Value = "k";
                    Temptod5kwh_h1.Attributes.Append(attributeprkwhtod1);
                    attributeprkwhtod11 = xml_doc.CreateAttribute("VALUE");
                    // attributeprkwhtod11.Value = temptod1kwhh1;
                    if (tod5kwh[1].Length > 0 && tod5kwh[1] != "")
                    {
                        attributeprkwhtod11.Value = tod5kwh[1];
                    }
                    else
                    {
                        attributeprkwhtod11.Value = "0.00";
                    }
                    Temptod5kwh_h1.Attributes.Append(attributeprkwhtod11);
                    h1rtc.AppendChild(Temptod5kwh_h1);
                    ///tod6kwh
                    attributeprkwhtod121 = xml_doc.CreateAttribute("TOD");
                    attributeprkwhtod121.Value = "6";
                    Temptod6kwh_h1.Attributes.Append(attributeprkwhtod121);
                    attributeprkwhtod12 = xml_doc.CreateAttribute("PARAMCODE");
                    attributeprkwhtod12.Value = "P7-1-18-0-0";
                    Temptod6kwh_h1.Attributes.Append(attributeprkwhtod12);
                    attributeprkwhtod1 = xml_doc.CreateAttribute("UNIT");
                    attributeprkwhtod1.Value = "k";
                    Temptod6kwh_h1.Attributes.Append(attributeprkwhtod1);
                    attributeprkwhtod11 = xml_doc.CreateAttribute("VALUE");
                    // attributeprkwhtod11.Value = temptod2kwhh1;
                    if (tod6kwh[1].Length > 0 && tod6kwh[1] != "")
                    {
                        attributeprkwhtod11.Value = tod6kwh[1];
                    }
                    else
                    {
                        attributeprkwhtod11.Value = "0.00";
                    }
                    Temptod6kwh_h1.Attributes.Append(attributeprkwhtod11);
                    h1rtc.AppendChild(Temptod6kwh_h1);

                    ///h1md
                    attributeprmdd2 = xml_doc.CreateAttribute("OCCDATE");
                    hh1 = new string[0];


                    hh1 = md[1].Split(',');
                    if (hh1[1] != "00/00/00 00:00:00")
                    {
                        attributeprmdd2.Value = hh1[1];
                    }
                    else
                    {
                        attributeprmdd2.Value = "00/00/00 00:00:00";
                    }
                    //  attributeprmdd2.Value = md[1].Substring(h, 17);
                    Tempmd_H1.Attributes.Append(attributeprmdd2);
                    attributeprmd2 = xml_doc.CreateAttribute("PARAMCODE");
                    attributeprmd2.Value = "P7-4-6-18-0";
                    Tempmd_H1.Attributes.Append(attributeprmd2);
                    attributeprmd = xml_doc.CreateAttribute("UNIT");
                    attributeprmd.Value = "k";
                    Tempmd_H1.Attributes.Append(attributeprmd);
                    attributeprmd1 = xml_doc.CreateAttribute("VALUE");
                    //  attributeprmd1.Value = h1md;
                    hh1 = new string[0];


                    hh1 = md[1].Split(',');
                    if (hh1[0] != "")
                    //if (md[1].Substring(0, h).Length > 0 && md[1].Substring(0, h) != "")
                    {
                        attributeprmd1.Value = hh1[0];
                    }
                    else
                    {
                        attributeprmd1.Value = "0.00";
                    }
                    Tempmd_H1.Attributes.Append(attributeprmd1);
                    h1rtc.AppendChild(Tempmd_H1);
                    //tod1md//
                    attributetod1mdd2 = xml_doc.CreateAttribute("OCCDATE");
                    hh1 = new string[0];


                    hh1 = tod1md[1].Split(',');
                    if (hh1[1] != "00/00/00 00:00:00")
                    {
                        attributetod1mdd2.Value = hh1[1];
                    }
                    else
                    {
                        attributetod1mdd2.Value = "00/00/00 00:00:00";
                    }

                    Temptod1md_h1.Attributes.Append(attributetod1mdd2);
                    attributeprmdtod121 = xml_doc.CreateAttribute("TOD");
                    attributeprmdtod121.Value = "1";
                    Temptod1md_h1.Attributes.Append(attributeprmdtod121);
                    attributetod1mdd21 = xml_doc.CreateAttribute("PARAMCODE");
                    attributetod1mdd21.Value = "P7-4-6-18-0";
                    Temptod1md_h1.Attributes.Append(attributetod1mdd21);
                    attributetod1mdd = xml_doc.CreateAttribute("UNIT");
                    attributetod1mdd.Value = "k";
                    Temptod1md_h1.Attributes.Append(attributetod1mdd);
                    attributetod1mdd1 = xml_doc.CreateAttribute("VALUE");
                    // attributetod1mdd1.Value = temptod1mdh1;
                    hh1 = new string[0];


                    hh1 = tod1md[1].Split(',');
                    if (hh1[0] != "")
                    {
                        attributetod1mdd1.Value = hh1[0];
                    }
                    else
                    {
                        attributetod1mdd1.Value = "0";
                    }

                    Temptod1md_h1.Attributes.Append(attributetod1mdd1);
                    h1rtc.AppendChild(Temptod1md_h1);
                    ///tod2h1//
                    attributetod1mdd2 = xml_doc.CreateAttribute("OCCDATE");
                    hh1 = new string[0];


                    hh1 = tod2md[1].Split(',');
                    if (hh1[1] != "00/00/00 00:00:00")
                    {
                        attributetod1mdd2.Value = hh1[1];
                    }
                    else
                    {
                        attributetod1mdd2.Value = "00/00/00 00:00:00";
                    }

                    Temptod2md_h1.Attributes.Append(attributetod1mdd2);
                    attributeprmdtod121 = xml_doc.CreateAttribute("TOD");
                    attributeprmdtod121.Value = "2";
                    Temptod2md_h1.Attributes.Append(attributeprmdtod121);
                    attributetod1mdd21 = xml_doc.CreateAttribute("PARAMCODE");
                    attributetod1mdd21.Value = "P7-4-6-18-0";
                    Temptod2md_h1.Attributes.Append(attributetod1mdd21);
                    attributetod1mdd = xml_doc.CreateAttribute("UNIT");
                    attributetod1mdd.Value = "k";
                    Temptod2md_h1.Attributes.Append(attributetod1mdd);
                    attributetod1mdd1 = xml_doc.CreateAttribute("VALUE");
                    // attributetod1mdd1.Value = temptod2mdh1;
                    hh1 = new string[0];


                    hh1 = tod2md[1].Split(',');
                    if (hh1[0] != "")
                    {
                        attributetod1mdd1.Value = hh1[0];
                    }
                    else
                    {
                        attributetod1mdd1.Value = "0";
                    }

                    Temptod2md_h1.Attributes.Append(attributetod1mdd1);
                    h1rtc.AppendChild(Temptod2md_h1);
                    ////tod3md//
                    attributetod1mdd2 = xml_doc.CreateAttribute("OCCDATE");
                    hh1 = new string[0];


                    hh1 = tod3md[1].Split(',');
                    if (hh1[1] != "00/00/00 00:00:00")
                    {
                        attributetod1mdd2.Value = hh1[1];
                    }
                    else
                    {
                        attributetod1mdd2.Value = "00/00/00 00:00:00";
                    }

                    Temptod3md_h1.Attributes.Append(attributetod1mdd2);
                    attributeprmdtod121 = xml_doc.CreateAttribute("TOD");
                    attributeprmdtod121.Value = "3";
                    Temptod3md_h1.Attributes.Append(attributeprmdtod121);
                    attributetod1mdd21 = xml_doc.CreateAttribute("PARAMCODE");
                    attributetod1mdd21.Value = "P7-4-6-18-0";
                    Temptod3md_h1.Attributes.Append(attributetod1mdd21);
                    attributetod1mdd = xml_doc.CreateAttribute("UNIT");
                    attributetod1mdd.Value = "k";
                    Temptod3md_h1.Attributes.Append(attributetod1mdd);
                    attributetod1mdd1 = xml_doc.CreateAttribute("VALUE");
                    // attributetod1mdd1.Value = temptod1mdh1;
                    hh1 = new string[0];


                    hh1 = tod3md[1].Split(',');
                    if (hh1[0] != "")
                    {
                        attributetod1mdd1.Value = hh1[0];
                    }
                    else
                    {
                        attributetod1mdd1.Value = "0";
                    }

                    Temptod3md_h1.Attributes.Append(attributetod1mdd1);
                    h1rtc.AppendChild(Temptod3md_h1);
                    ///tod4h1//
                    attributetod1mdd2 = xml_doc.CreateAttribute("OCCDATE");
                    hh1 = new string[0];


                    hh1 = tod4md[1].Split(',');
                    if (hh1[1] != "00/00/00 00:00:00")
                    {
                        attributetod1mdd2.Value = hh1[1];
                    }
                    else
                    {
                        attributetod1mdd2.Value = "00/00/00 00:00:00";
                    }

                    Temptod4md_h1.Attributes.Append(attributetod1mdd2);
                    attributeprmdtod121 = xml_doc.CreateAttribute("TOD");
                    attributeprmdtod121.Value = "4";
                    Temptod4md_h1.Attributes.Append(attributeprmdtod121);
                    attributetod1mdd21 = xml_doc.CreateAttribute("PARAMCODE");
                    attributetod1mdd21.Value = "P7-4-6-18-0";
                    Temptod4md_h1.Attributes.Append(attributetod1mdd21);
                    attributetod1mdd = xml_doc.CreateAttribute("UNIT");
                    attributetod1mdd.Value = "k";
                    Temptod4md_h1.Attributes.Append(attributetod1mdd);
                    attributetod1mdd1 = xml_doc.CreateAttribute("VALUE");
                    // attributetod1mdd1.Value = temptod2mdh1;
                    hh1 = new string[0];


                    hh1 = tod4md[1].Split(',');
                    if (hh1[0] != "")
                    {
                        attributetod1mdd1.Value = hh1[0];
                    }
                    else
                    {
                        attributetod1mdd1.Value = "0";
                    }

                    Temptod4md_h1.Attributes.Append(attributetod1mdd1);
                    h1rtc.AppendChild(Temptod4md_h1);
                    ////tod5md//
                    attributetod1mdd2 = xml_doc.CreateAttribute("OCCDATE");
                    hh1 = new string[0];


                    hh1 = tod5md[1].Split(',');
                    if (hh1[1] != "00/00/00 00:00:00")
                    {
                        attributetod1mdd2.Value = hh1[1];
                    }
                    else
                    {
                        attributetod1mdd2.Value = "00/00/00 00:00:00";
                    }

                    Temptod5md_h1.Attributes.Append(attributetod1mdd2);
                    attributeprmdtod121 = xml_doc.CreateAttribute("TOD");
                    attributeprmdtod121.Value = "5";
                    Temptod5md_h1.Attributes.Append(attributeprmdtod121);
                    attributetod1mdd21 = xml_doc.CreateAttribute("PARAMCODE");
                    attributetod1mdd21.Value = "P7-4-6-18-0";
                    Temptod5md_h1.Attributes.Append(attributetod1mdd21);
                    attributetod1mdd = xml_doc.CreateAttribute("UNIT");
                    attributetod1mdd.Value = "k";
                    Temptod5md_h1.Attributes.Append(attributetod1mdd);
                    attributetod1mdd1 = xml_doc.CreateAttribute("VALUE");
                    // attributetod1mdd1.Value = temptod1mdh1;
                    hh1 = new string[0];


                    hh1 = tod5md[1].Split(',');
                    if (hh1[0] != "")
                    {
                        attributetod1mdd1.Value = hh1[0];
                    }
                    else
                    {
                        attributetod1mdd1.Value = "0";
                    }

                    Temptod5md_h1.Attributes.Append(attributetod1mdd1);
                    h1rtc.AppendChild(Temptod5md_h1);
                    ///tod6h1//
                    attributetod1mdd2 = xml_doc.CreateAttribute("OCCDATE");
                    hh1 = new string[0];


                    hh1 = tod6md[1].Split(',');
                    if (hh1[1] != "00/00/00 00:00:00")
                    {
                        attributetod1mdd2.Value = hh1[1];
                    }
                    else
                    {
                        attributetod1mdd2.Value = "00/00/00 00:00:00";
                    }

                    Temptod6md_h1.Attributes.Append(attributetod1mdd2);
                    attributeprmdtod121 = xml_doc.CreateAttribute("TOD");
                    attributeprmdtod121.Value = "6";
                    Temptod6md_h1.Attributes.Append(attributeprmdtod121);
                    attributetod1mdd21 = xml_doc.CreateAttribute("PARAMCODE");
                    attributetod1mdd21.Value = "P7-4-6-18-0";
                    Temptod6md_h1.Attributes.Append(attributetod1mdd21);
                    attributetod1mdd = xml_doc.CreateAttribute("UNIT");
                    attributetod1mdd.Value = "k";
                    Temptod6md_h1.Attributes.Append(attributetod1mdd);
                    attributetod1mdd1 = xml_doc.CreateAttribute("VALUE");
                    // attributetod1mdd1.Value = temptod2mdh1;
                    hh1 = new string[0];


                    hh1 = tod6md[1].Split(',');
                    if (hh1[0] != "")
                    {
                        attributetod1mdd1.Value = hh1[0];
                    }
                    else
                    {
                        attributetod1mdd1.Value = "0";
                    }

                    Temptod6md_h1.Attributes.Append(attributetod1mdd1);
                    h1rtc.AppendChild(Temptod6md_h1);
                }

                ///d3-02///
                if (md.Length > 2 && md[2] != "")
                {
                    if (kwh.Length > 5)
                    {
                        attributert = xml_doc.CreateAttribute("DATETIME");
                        hh1 = new string[0];


                        hh1 = md[1].Split(',');
                        if (hh1[1] != "00/00/00 00:00:00")
                        {
                            attributert.Value = hh1[1];
                        }
                        else
                        {
                            attributert.Value = "00/00/00 00:00:00";
                        }
                        //  attributert.Value = md[1].Substring(h, 8) + "00:00"; ;
                        h2rtc.Attributes.Append(attributert);
                        attribute1rt = xml_doc.CreateAttribute("MECHANSIM");
                        attribute1rt.Value = "AUTO";
                        h2rtc.Attributes.Append(attribute1rt);
                        //Meter31.AppendChild(prsntrtc);
                        Meter31.AppendChild(h2rtc);
                        attributert2 = xml_doc.CreateAttribute("DATETIME");
                        hh1 = new string[0];


                        hh1 = md[2].Split(',');
                        if (hh1[1] != "00/00/00 00:00:00")
                        {
                            attributert2.Value = hh1[1];
                        }
                        else
                        {
                            attributert2.Value = "00/00/00 00:00:00";
                        }
                        // attributert2.Value = md[2].Substring(h, 8) + "00:00"; ;
                        h2rtc2.Attributes.Append(attributert2);
                        attribute1rt2 = xml_doc.CreateAttribute("MECHANSIM");
                        attribute1rt2.Value = "AUTO";
                        h2rtc2.Attributes.Append(attribute1rt2);
                        h2rtc.AppendChild(h2rtc2);

                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P7-1-5-0-0";
                        TempkWh_H2.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "k";
                        TempkWh_H2.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        //  attributeprkwh1.Value = tempkwhh2;
                        if (kwh[2].Length > 0 && kwh[2] != "")
                        {
                            attributeprkwh1.Value = kwh[2];
                        }
                        else
                        {
                            attributeprkwh1.Value = "0.00";
                        }
                        TempkWh_H2.Attributes.Append(attributeprkwh1);
                        h2rtc.AppendChild(TempkWh_H2);
                        ///tod1kwh
                        attributeprkwhtod121 = xml_doc.CreateAttribute("TOD");
                        attributeprkwhtod121.Value = "1";
                        Temptod1kwh_h2.Attributes.Append(attributeprkwhtod121);
                        attributeprkwhtod12 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwhtod12.Value = "P7-1-18-0-0";
                        Temptod1kwh_h2.Attributes.Append(attributeprkwhtod12);
                        attributeprkwhtod1 = xml_doc.CreateAttribute("UNIT");
                        attributeprkwhtod1.Value = "k";
                        Temptod1kwh_h2.Attributes.Append(attributeprkwhtod1);
                        attributeprkwhtod11 = xml_doc.CreateAttribute("VALUE");
                        // attributeprkwhtod11.Value = temptod1kwhh2;
                        if (tod1kwh[2].Length > 0 && tod1kwh[2] != "")
                        {
                            attributeprkwhtod11.Value = tod1kwh[2];
                        }
                        else
                        {
                            attributeprkwhtod11.Value = "0.00";
                        }
                        Temptod1kwh_h2.Attributes.Append(attributeprkwhtod11);
                        h2rtc.AppendChild(Temptod1kwh_h2);
                        ///tod2kwh
                        attributeprkwhtod121 = xml_doc.CreateAttribute("TOD");
                        attributeprkwhtod121.Value = "2";
                        Temptod2kwh_h2.Attributes.Append(attributeprkwhtod121);
                        attributeprkwhtod12 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwhtod12.Value = "P7-1-18-0-0";
                        Temptod2kwh_h2.Attributes.Append(attributeprkwhtod12);
                        attributeprkwhtod1 = xml_doc.CreateAttribute("UNIT");
                        attributeprkwhtod1.Value = "k";
                        Temptod2kwh_h2.Attributes.Append(attributeprkwhtod1);
                        attributeprkwhtod11 = xml_doc.CreateAttribute("VALUE");
                        //  attributeprkwhtod11.Value = temptod2kwhh2;
                        if (tod2kwh[2].Length > 0 && tod2kwh[2] != "")
                        {
                            attributeprkwhtod11.Value = tod2kwh[2];
                        }
                        else
                        {
                            attributeprkwhtod11.Value = "0.00";
                        }
                        Temptod2kwh_h2.Attributes.Append(attributeprkwhtod11);
                        h2rtc.AppendChild(Temptod2kwh_h2);
                        ///tod3kwh//
                        attributeprkwhtod121 = xml_doc.CreateAttribute("TOD");
                        attributeprkwhtod121.Value = "3";
                        Temptod3kwh_h2.Attributes.Append(attributeprkwhtod121);
                        attributeprkwhtod12 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwhtod12.Value = "P7-1-18-0-0";
                        Temptod3kwh_h2.Attributes.Append(attributeprkwhtod12);
                        attributeprkwhtod1 = xml_doc.CreateAttribute("UNIT");
                        attributeprkwhtod1.Value = "k";
                        Temptod3kwh_h2.Attributes.Append(attributeprkwhtod1);
                        attributeprkwhtod11 = xml_doc.CreateAttribute("VALUE");
                        // attributeprkwhtod11.Value = temptod1kwhh2;
                        if (tod3kwh[2].Length > 0 && tod3kwh[2] != "")
                        {
                            attributeprkwhtod11.Value = tod3kwh[2];
                        }
                        else
                        {
                            attributeprkwhtod11.Value = "0.00";
                        }
                        Temptod3kwh_h2.Attributes.Append(attributeprkwhtod11);
                        h2rtc.AppendChild(Temptod3kwh_h2);
                        ///tod4kwh
                        attributeprkwhtod121 = xml_doc.CreateAttribute("TOD");
                        attributeprkwhtod121.Value = "4";
                        Temptod4kwh_h2.Attributes.Append(attributeprkwhtod121);
                        attributeprkwhtod12 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwhtod12.Value = "P7-1-18-0-0";
                        Temptod4kwh_h2.Attributes.Append(attributeprkwhtod12);
                        attributeprkwhtod1 = xml_doc.CreateAttribute("UNIT");
                        attributeprkwhtod1.Value = "k";
                        Temptod4kwh_h2.Attributes.Append(attributeprkwhtod1);
                        attributeprkwhtod11 = xml_doc.CreateAttribute("VALUE");
                        //  attributeprkwhtod11.Value = temptod2kwhh2;
                        if (tod4kwh[2].Length > 0 && tod4kwh[2] != "")
                        {
                            attributeprkwhtod11.Value = tod4kwh[2];
                        }
                        else
                        {
                            attributeprkwhtod11.Value = "0.00";
                        }
                        Temptod4kwh_h2.Attributes.Append(attributeprkwhtod11);
                        h2rtc.AppendChild(Temptod4kwh_h2);
                        ///tod5kwh//
                        attributeprkwhtod121 = xml_doc.CreateAttribute("TOD");
                        attributeprkwhtod121.Value = "5";
                        Temptod5kwh_h2.Attributes.Append(attributeprkwhtod121);
                        attributeprkwhtod12 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwhtod12.Value = "P7-1-18-0-0";
                        Temptod5kwh_h2.Attributes.Append(attributeprkwhtod12);
                        attributeprkwhtod1 = xml_doc.CreateAttribute("UNIT");
                        attributeprkwhtod1.Value = "k";
                        Temptod5kwh_h2.Attributes.Append(attributeprkwhtod1);
                        attributeprkwhtod11 = xml_doc.CreateAttribute("VALUE");
                        // attributeprkwhtod11.Value = temptod1kwhh2;
                        if (tod5kwh[2].Length > 0 && tod5kwh[2] != "")
                        {
                            attributeprkwhtod11.Value = tod5kwh[2];
                        }
                        else
                        {
                            attributeprkwhtod11.Value = "0.00";
                        }
                        Temptod5kwh_h2.Attributes.Append(attributeprkwhtod11);
                        h2rtc.AppendChild(Temptod5kwh_h2);
                        ///tod6kwh
                        attributeprkwhtod121 = xml_doc.CreateAttribute("TOD");
                        attributeprkwhtod121.Value = "6";
                        Temptod6kwh_h2.Attributes.Append(attributeprkwhtod121);
                        attributeprkwhtod12 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwhtod12.Value = "P7-1-18-0-0";
                        Temptod6kwh_h2.Attributes.Append(attributeprkwhtod12);
                        attributeprkwhtod1 = xml_doc.CreateAttribute("UNIT");
                        attributeprkwhtod1.Value = "k";
                        Temptod6kwh_h2.Attributes.Append(attributeprkwhtod1);
                        attributeprkwhtod11 = xml_doc.CreateAttribute("VALUE");
                        //  attributeprkwhtod11.Value = temptod2kwhh2;
                        if (tod6kwh[2].Length > 0 && tod6kwh[2] != "")
                        {
                            attributeprkwhtod11.Value = tod6kwh[2];
                        }
                        else
                        {
                            attributeprkwhtod11.Value = "0.00";
                        }
                        Temptod6kwh_h2.Attributes.Append(attributeprkwhtod11);
                        h2rtc.AppendChild(Temptod6kwh_h2);
                        ///h1md
                        attributeprmdd2 = xml_doc.CreateAttribute("OCCDATE");
                        hh1 = new string[0];


                        hh1 = md[2].Split(',');
                        if (hh1[1] != "00/00/00 00:00:00")
                        {
                            attributeprmdd2.Value = hh1[1];
                        }
                        else
                        {
                            attributeprmdd2.Value = "00/00/00 00:00:00";
                        }
                        //   attributeprmdd2.Value = md[2].Substring(h, 17);
                        Tempmd_H2.Attributes.Append(attributeprmdd2);
                        attributeprmd2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprmd2.Value = "P7-4-6-18-0";
                        Tempmd_H2.Attributes.Append(attributeprmd2);
                        attributeprmd = xml_doc.CreateAttribute("UNIT");
                        attributeprmd.Value = "k";
                        Tempmd_H2.Attributes.Append(attributeprmd);
                        attributeprmd1 = xml_doc.CreateAttribute("VALUE");
                        //  attributeprmd1.Value = h2md;
                        hh1 = new string[0];


                        hh1 = md[2].Split(',');
                        if (hh1[0] != "")
                        {
                            attributeprmd1.Value = hh1[0];
                        }
                        else
                        {
                            attributeprmd1.Value = "0";
                        }

                        Tempmd_H2.Attributes.Append(attributeprmd1);
                        h2rtc.AppendChild(Tempmd_H2);
                        //tod1md//
                        attributetod1mdd2 = xml_doc.CreateAttribute("OCCDATE");
                        hh1 = new string[0];


                        hh1 = tod1md[2].Split(',');
                        if (hh1[1] != "00/00/00 00:00:00")
                        {
                            attributetod1mdd2.Value = hh1[1];
                        }
                        else
                        {
                            attributetod1mdd2.Value = "00/00/00 00:00:00";
                        }

                        Temptod1md_h2.Attributes.Append(attributetod1mdd2);
                        attributeprmdtod121 = xml_doc.CreateAttribute("TOD");
                        attributeprmdtod121.Value = "1";
                        Temptod1md_h2.Attributes.Append(attributeprmdtod121);
                        attributetod1mdd21 = xml_doc.CreateAttribute("PARAMCODE");
                        attributetod1mdd21.Value = "P7-4-6-18-0";
                        Temptod1md_h2.Attributes.Append(attributetod1mdd21);
                        attributetod1mdd = xml_doc.CreateAttribute("UNIT");
                        attributetod1mdd.Value = "k";
                        Temptod1md_h2.Attributes.Append(attributetod1mdd);
                        attributetod1mdd1 = xml_doc.CreateAttribute("VALUE");
                        hh1 = new string[0];


                        hh1 = tod1md[2].Split(',');

                        if (hh1[0] != "")
                        {
                            attributetod1mdd1.Value = hh1[0];
                        }
                        else
                        {
                            attributetod1mdd1.Value = "0";
                        }

                        Temptod1md_h2.Attributes.Append(attributetod1mdd1);
                        h2rtc.AppendChild(Temptod1md_h2);
                        ///tod2h1//
                        attributetod1mdd2 = xml_doc.CreateAttribute("OCCDATE");
                        hh1 = new string[0];


                        hh1 = tod2md[2].Split(',');
                        if (hh1[1] != "00/00/00 00:00:00")
                        {
                            attributetod1mdd2.Value = hh1[1];
                        }
                        else
                        {
                            attributetod1mdd2.Value = "00/00/00 00:00:00";
                        }

                        Temptod2md_h2.Attributes.Append(attributetod1mdd2);
                        attributeprmdtod121 = xml_doc.CreateAttribute("TOD");
                        attributeprmdtod121.Value = "2";
                        Temptod2md_h2.Attributes.Append(attributeprmdtod121);
                        attributetod1mdd21 = xml_doc.CreateAttribute("PARAMCODE");
                        attributetod1mdd21.Value = "P7-4-6-18-0";
                        Temptod2md_h2.Attributes.Append(attributetod1mdd21);
                        attributetod1mdd = xml_doc.CreateAttribute("UNIT");
                        attributetod1mdd.Value = "k";
                        Temptod2md_h2.Attributes.Append(attributetod1mdd);
                        attributetod1mdd1 = xml_doc.CreateAttribute("VALUE");
                        hh1 = new string[0];


                        hh1 = tod2md[2].Split(',');
                        if (hh1[0] != "")
                        {
                            attributetod1mdd1.Value = hh1[0];
                        }
                        else
                        {
                            attributetod1mdd1.Value = "0";
                        }

                        Temptod2md_h2.Attributes.Append(attributetod1mdd1);
                        h2rtc.AppendChild(Temptod2md_h2);
                        ///tod3md//
                        attributetod1mdd2 = xml_doc.CreateAttribute("OCCDATE");
                        hh1 = new string[0];


                        hh1 = tod3md[2].Split(',');
                        if (hh1[1] != "000/00/00 00:00:00")
                        {
                            attributetod1mdd2.Value = hh1[1];
                        }
                        else
                        {
                            attributetod1mdd2.Value = "00/00/00 00:00:00";
                        }

                        Temptod3md_h2.Attributes.Append(attributetod1mdd2);
                        attributeprmdtod121 = xml_doc.CreateAttribute("TOD");
                        attributeprmdtod121.Value = "3";
                        Temptod3md_h2.Attributes.Append(attributeprmdtod121);
                        attributetod1mdd21 = xml_doc.CreateAttribute("PARAMCODE");
                        attributetod1mdd21.Value = "P7-4-6-18-0";
                        Temptod3md_h2.Attributes.Append(attributetod1mdd21);
                        attributetod1mdd = xml_doc.CreateAttribute("UNIT");
                        attributetod1mdd.Value = "k";
                        Temptod3md_h2.Attributes.Append(attributetod1mdd);
                        attributetod1mdd1 = xml_doc.CreateAttribute("VALUE");
                        hh1 = new string[0];


                        hh1 = tod3md[2].Split(',');
                        if (hh1[0] != "")
                        {
                            attributetod1mdd1.Value = hh1[0];
                        }
                        else
                        {
                            attributetod1mdd1.Value = "0";
                        }

                        Temptod3md_h2.Attributes.Append(attributetod1mdd1);
                        h2rtc.AppendChild(Temptod3md_h2);
                        ///tod4h1//
                        attributetod1mdd2 = xml_doc.CreateAttribute("OCCDATE");
                        hh1 = new string[0];


                        hh1 = tod4md[2].Split(',');
                        if (hh1[1] != "00/00/00 00:00:00")
                        {
                            attributetod1mdd2.Value = hh1[1];
                        }
                        else
                        {
                            attributetod1mdd2.Value = "00/00/00 00:00:00";
                        }

                        Temptod4md_h2.Attributes.Append(attributetod1mdd2);
                        attributeprmdtod121 = xml_doc.CreateAttribute("TOD");
                        attributeprmdtod121.Value = "4";
                        Temptod4md_h2.Attributes.Append(attributeprmdtod121);
                        attributetod1mdd21 = xml_doc.CreateAttribute("PARAMCODE");
                        attributetod1mdd21.Value = "P7-4-6-18-0";
                        Temptod4md_h2.Attributes.Append(attributetod1mdd21);
                        attributetod1mdd = xml_doc.CreateAttribute("UNIT");
                        attributetod1mdd.Value = "k";
                        Temptod4md_h2.Attributes.Append(attributetod1mdd);
                        attributetod1mdd1 = xml_doc.CreateAttribute("VALUE");
                        hh1 = new string[0];


                        hh1 = tod4md[2].Split(',');
                        if (hh1[0] != "")
                        {
                            attributetod1mdd1.Value = hh1[0];
                        }
                        else
                        {
                            attributetod1mdd1.Value = "0";
                        }

                        Temptod4md_h2.Attributes.Append(attributetod1mdd1);
                        h2rtc.AppendChild(Temptod4md_h2);
                        ///tod5md//
                        attributetod1mdd2 = xml_doc.CreateAttribute("OCCDATE");
                        hh1 = new string[0];


                        hh1 = tod5md[2].Split(',');
                        if (hh1[1] != "00/00/00 00:00:00")
                        {
                            attributetod1mdd2.Value = hh1[1];
                        }
                        else
                        {
                            attributetod1mdd2.Value = "00/00/00 00:00:00";
                        }

                        Temptod5md_h2.Attributes.Append(attributetod1mdd2);
                        attributeprmdtod121 = xml_doc.CreateAttribute("TOD");
                        attributeprmdtod121.Value = "5";
                        Temptod5md_h2.Attributes.Append(attributeprmdtod121);
                        attributetod1mdd21 = xml_doc.CreateAttribute("PARAMCODE");
                        attributetod1mdd21.Value = "P7-4-6-18-0";
                        Temptod5md_h2.Attributes.Append(attributetod1mdd21);
                        attributetod1mdd = xml_doc.CreateAttribute("UNIT");
                        attributetod1mdd.Value = "k";
                        Temptod5md_h2.Attributes.Append(attributetod1mdd);
                        attributetod1mdd1 = xml_doc.CreateAttribute("VALUE");
                        hh1 = new string[0];


                        hh1 = tod5md[2].Split(',');
                        if (hh1[0] != "")
                        {
                            attributetod1mdd1.Value = hh1[0];
                        }
                        else
                        {
                            attributetod1mdd1.Value = "0";
                        }

                        Temptod5md_h2.Attributes.Append(attributetod1mdd1);
                        h2rtc.AppendChild(Temptod5md_h2);
                        ///tod6h1//
                        attributetod1mdd2 = xml_doc.CreateAttribute("OCCDATE");
                        hh1 = new string[0];


                        hh1 = tod6md[2].Split(',');
                        if (hh1[1] != "00/00/00 00:00:00")
                        {
                            attributetod1mdd2.Value = hh1[1];
                        }
                        else
                        {
                            attributetod1mdd2.Value = "00/00/00 00:00:00";
                        }

                        Temptod6md_h2.Attributes.Append(attributetod1mdd2);
                        attributeprmdtod121 = xml_doc.CreateAttribute("TOD");
                        attributeprmdtod121.Value = "6";
                        Temptod6md_h2.Attributes.Append(attributeprmdtod121);
                        attributetod1mdd21 = xml_doc.CreateAttribute("PARAMCODE");
                        attributetod1mdd21.Value = "P7-4-6-18-0";
                        Temptod6md_h2.Attributes.Append(attributetod1mdd21);
                        attributetod1mdd = xml_doc.CreateAttribute("UNIT");
                        attributetod1mdd.Value = "k";
                        Temptod6md_h2.Attributes.Append(attributetod1mdd);
                        attributetod1mdd1 = xml_doc.CreateAttribute("VALUE");
                        hh1 = new string[0];


                        hh1 = tod6md[2].Split(',');
                        if (hh1[0] != "")
                        {
                            attributetod1mdd1.Value = hh1[0];
                        }
                        else
                        {
                            attributetod1mdd1.Value = "0";
                        }

                        Temptod6md_h2.Attributes.Append(attributetod1mdd1);
                        h2rtc.AppendChild(Temptod6md_h2);
                    }

                    ///d3-03//
                    if (md.Length > 3 && md[3] != "")
                    {

                        attributert = xml_doc.CreateAttribute("DATETIME");
                        hh1 = new string[0];


                        hh1 = md[2].Split(',');
                        if (hh1[1] != "00/00/00 00:00:00")
                        {
                            attributert.Value = hh1[1];
                        }
                        else
                        {
                            attributert.Value = "00/00/00 00:00:00";
                        }
                        // attributert.Value = md[2].Substring(h, 8) + "00:00"; ;
                        h3rtc.Attributes.Append(attributert);
                        attribute1rt = xml_doc.CreateAttribute("MECHANSIM");
                        attribute1rt.Value = "AUTO";
                        h3rtc.Attributes.Append(attribute1rt);
                        //Meter31.AppendChild(prsntrtc);
                        Meter31.AppendChild(h3rtc);
                        attributert2 = xml_doc.CreateAttribute("DATETIME");
                        hh1 = new string[0];


                        hh1 = md[3].Split(',');
                        if (hh1[1] != "00/00/00 00:00:00")
                        {
                            attributert2.Value = hh1[1];
                        }
                        else
                        {
                            attributert2.Value = "00/00/00 00:00:00";
                        }
                        // attributert2.Value = md[3].Substring(h, 8) + "00:00"; ;
                        h3rtc2.Attributes.Append(attributert2);
                        attribute1rt2 = xml_doc.CreateAttribute("MECHANSIM");
                        attribute1rt2.Value = "AUTO";
                        h3rtc2.Attributes.Append(attribute1rt2);
                        h3rtc.AppendChild(h3rtc2);

                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P7-1-5-0-0";
                        TempkWh_H3.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "k";
                        TempkWh_H3.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        if (kwh[3].Length > 0 && kwh[3] != "")
                        {
                            attributeprkwh1.Value = kwh[3];
                        }
                        else
                        {
                            attributeprkwh1.Value = "0.00";
                        }
                        TempkWh_H3.Attributes.Append(attributeprkwh1);
                        h3rtc.AppendChild(TempkWh_H3);
                        ///tod1kwh
                        attributeprkwhtod121 = xml_doc.CreateAttribute("TOD");
                        attributeprkwhtod121.Value = "1";
                        Temptod1kwh_h3.Attributes.Append(attributeprkwhtod121);
                        attributeprkwhtod12 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwhtod12.Value = "P7-1-18-0-0";
                        Temptod1kwh_h3.Attributes.Append(attributeprkwhtod12);
                        attributeprkwhtod1 = xml_doc.CreateAttribute("UNIT");
                        attributeprkwhtod1.Value = "k";
                        Temptod1kwh_h3.Attributes.Append(attributeprkwhtod1);
                        attributeprkwhtod11 = xml_doc.CreateAttribute("VALUE");
                        if (tod1kwh[3].Length > 0 && tod1kwh[3] != "")
                        {
                            attributeprkwhtod11.Value = tod1kwh[3];
                        }
                        else
                        {
                            attributeprkwhtod11.Value = "0.00";
                        }
                        Temptod1kwh_h3.Attributes.Append(attributeprkwhtod11);
                        h3rtc.AppendChild(Temptod1kwh_h3);
                        ///tod2kwh
                        attributeprkwhtod121 = xml_doc.CreateAttribute("TOD");
                        attributeprkwhtod121.Value = "2";
                        Temptod2kwh_h3.Attributes.Append(attributeprkwhtod121);
                        attributeprkwhtod12 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwhtod12.Value = "P7-1-18-0-0";
                        Temptod2kwh_h3.Attributes.Append(attributeprkwhtod12);
                        attributeprkwhtod1 = xml_doc.CreateAttribute("UNIT");
                        attributeprkwhtod1.Value = "k";
                        Temptod2kwh_h3.Attributes.Append(attributeprkwhtod1);
                        attributeprkwhtod11 = xml_doc.CreateAttribute("VALUE");
                        if (tod2kwh[3].Length > 0 && tod2kwh[3] != "")
                        {
                            attributeprkwhtod11.Value = tod2kwh[3];
                        }
                        else
                        {
                            attributeprkwhtod11.Value = "0.00";
                        }
                        Temptod2kwh_h3.Attributes.Append(attributeprkwhtod11);
                        h3rtc.AppendChild(Temptod2kwh_h3);
                        ///tod3kwh//
                        attributeprkwhtod121 = xml_doc.CreateAttribute("TOD");
                        attributeprkwhtod121.Value = "3";
                        Temptod3kwh_h3.Attributes.Append(attributeprkwhtod121);
                        attributeprkwhtod12 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwhtod12.Value = "P7-1-18-0-0";
                        Temptod3kwh_h3.Attributes.Append(attributeprkwhtod12);
                        attributeprkwhtod1 = xml_doc.CreateAttribute("UNIT");
                        attributeprkwhtod1.Value = "k";
                        Temptod3kwh_h3.Attributes.Append(attributeprkwhtod1);
                        attributeprkwhtod11 = xml_doc.CreateAttribute("VALUE");
                        if (tod3kwh[3].Length > 0 && tod3kwh[3] != "")
                        {
                            attributeprkwhtod11.Value = tod3kwh[3];
                        }
                        else
                        {
                            attributeprkwhtod11.Value = "0.00";
                        }
                        Temptod3kwh_h3.Attributes.Append(attributeprkwhtod11);
                        h3rtc.AppendChild(Temptod3kwh_h3);
                        ///tod4kwh
                        attributeprkwhtod121 = xml_doc.CreateAttribute("TOD");
                        attributeprkwhtod121.Value = "4";
                        Temptod4kwh_h3.Attributes.Append(attributeprkwhtod121);
                        attributeprkwhtod12 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwhtod12.Value = "P7-1-18-0-0";
                        Temptod4kwh_h3.Attributes.Append(attributeprkwhtod12);
                        attributeprkwhtod1 = xml_doc.CreateAttribute("UNIT");
                        attributeprkwhtod1.Value = "k";
                        Temptod4kwh_h3.Attributes.Append(attributeprkwhtod1);
                        attributeprkwhtod11 = xml_doc.CreateAttribute("VALUE");
                        if (tod4kwh[3].Length > 0 && tod4kwh[3] != "")
                        {
                            attributeprkwhtod11.Value = tod4kwh[3];
                        }
                        else
                        {
                            attributeprkwhtod11.Value = "0.00";
                        }
                        Temptod4kwh_h3.Attributes.Append(attributeprkwhtod11);
                        h3rtc.AppendChild(Temptod4kwh_h3);
                        ///tod5kwh//
                        attributeprkwhtod121 = xml_doc.CreateAttribute("TOD");
                        attributeprkwhtod121.Value = "5";
                        Temptod5kwh_h3.Attributes.Append(attributeprkwhtod121);
                        attributeprkwhtod12 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwhtod12.Value = "P7-1-18-0-0";
                        Temptod5kwh_h3.Attributes.Append(attributeprkwhtod12);
                        attributeprkwhtod1 = xml_doc.CreateAttribute("UNIT");
                        attributeprkwhtod1.Value = "k";
                        Temptod5kwh_h3.Attributes.Append(attributeprkwhtod1);
                        attributeprkwhtod11 = xml_doc.CreateAttribute("VALUE");
                        if (tod5kwh[3].Length > 0 && tod5kwh[3] != "")
                        {
                            attributeprkwhtod11.Value = tod5kwh[3];
                        }
                        else
                        {
                            attributeprkwhtod11.Value = "0.00";
                        }
                        Temptod5kwh_h3.Attributes.Append(attributeprkwhtod11);
                        h3rtc.AppendChild(Temptod5kwh_h3);
                        ///tod6kwh
                        attributeprkwhtod121 = xml_doc.CreateAttribute("TOD");
                        attributeprkwhtod121.Value = "6";
                        Temptod6kwh_h3.Attributes.Append(attributeprkwhtod121);
                        attributeprkwhtod12 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwhtod12.Value = "P7-1-18-0-0";
                        Temptod6kwh_h3.Attributes.Append(attributeprkwhtod12);
                        attributeprkwhtod1 = xml_doc.CreateAttribute("UNIT");
                        attributeprkwhtod1.Value = "k";
                        Temptod6kwh_h3.Attributes.Append(attributeprkwhtod1);
                        attributeprkwhtod11 = xml_doc.CreateAttribute("VALUE");
                        if (tod6kwh[3].Length > 0 && tod6kwh[3] != "")
                        {
                            attributeprkwhtod11.Value = tod6kwh[3];
                        }
                        else
                        {
                            attributeprkwhtod11.Value = "0.00";
                        }
                        Temptod6kwh_h3.Attributes.Append(attributeprkwhtod11);
                        h3rtc.AppendChild(Temptod6kwh_h3);
                        ///h1md
                        attributeprmdd2 = xml_doc.CreateAttribute("OCCDATE");
                        hh1 = new string[0];


                        hh1 = md[3].Split(',');
                        if (hh1[1] != "00/00/00 00:00:00")
                        {
                            attributeprmdd2.Value = hh1[1];
                        }
                        else
                        {
                            attributeprmdd2.Value = "00/00/00 00:00:00";
                        }

                        Tempmd_H3.Attributes.Append(attributeprmdd2);
                        attributeprmd2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprmd2.Value = "P7-4-6-18-0";
                        Tempmd_H3.Attributes.Append(attributeprmd2);
                        attributeprmd = xml_doc.CreateAttribute("UNIT");
                        attributeprmd.Value = "k";
                        Tempmd_H3.Attributes.Append(attributeprmd);
                        attributeprmd1 = xml_doc.CreateAttribute("VALUE");
                        hh1 = new string[0];


                        hh1 = md[3].Split(',');
                        if (hh1[0] != "")
                        {
                            attributeprmd1.Value = hh1[0];
                        }
                        else
                        {
                            attributeprmd1.Value = "0";
                        }

                        Tempmd_H3.Attributes.Append(attributeprmd1);
                        h3rtc.AppendChild(Tempmd_H3);
                        //tod1md//
                        attributetod1mdd2 = xml_doc.CreateAttribute("OCCDATE");
                        hh1 = new string[0];


                        hh1 = tod1md[3].Split(',');
                        if (hh1[1] != "00/00/00 00:00:00")
                        {
                            attributetod1mdd2.Value = hh1[1];
                        }
                        else
                        {
                            attributetod1mdd2.Value = "00/00/00 00:00:00";
                        }

                        Temptod1md_h3.Attributes.Append(attributetod1mdd2);
                        attributeprmdtod121 = xml_doc.CreateAttribute("TOD");
                        attributeprmdtod121.Value = "1";
                        Temptod1md_h3.Attributes.Append(attributeprmdtod121);
                        attributetod1mdd21 = xml_doc.CreateAttribute("PARAMCODE");
                        attributetod1mdd21.Value = "P7-4-6-18-0";
                        Temptod1md_h3.Attributes.Append(attributetod1mdd21);
                        attributetod1mdd = xml_doc.CreateAttribute("UNIT");
                        attributetod1mdd.Value = "k";
                        Temptod1md_h3.Attributes.Append(attributetod1mdd);
                        attributetod1mdd1 = xml_doc.CreateAttribute("VALUE");
                        hh1 = new string[0];


                        hh1 = tod1md[3].Split(',');
                        if (hh1[0] != "")
                        {
                            attributetod1mdd1.Value = hh1[0];
                        }
                        else
                        {
                            attributetod1mdd1.Value = "0";
                        }

                        Temptod1md_h3.Attributes.Append(attributetod1mdd1);
                        h3rtc.AppendChild(Temptod1md_h3);
                        ///tod2h1//
                        attributetod1mdd2 = xml_doc.CreateAttribute("OCCDATE");
                        hh1 = new string[0];


                        hh1 = tod2md[3].Split(',');
                        if (hh1[1] != "00/00/00 00:00:00")
                        {
                            attributetod1mdd2.Value = hh1[1];
                        }
                        else
                        {
                            attributetod1mdd2.Value = "00/00/00 00:00:00";
                        }

                        Temptod2md_h3.Attributes.Append(attributetod1mdd2);
                        attributeprmdtod121 = xml_doc.CreateAttribute("TOD");
                        attributeprmdtod121.Value = "2";
                        Temptod2md_h3.Attributes.Append(attributeprmdtod121);
                        attributetod1mdd21 = xml_doc.CreateAttribute("PARAMCODE");
                        attributetod1mdd21.Value = "P7-4-6-18-0";
                        Temptod2md_h3.Attributes.Append(attributetod1mdd21);
                        attributetod1mdd = xml_doc.CreateAttribute("UNIT");
                        attributetod1mdd.Value = "k";
                        Temptod2md_h3.Attributes.Append(attributetod1mdd);
                        attributetod1mdd1 = xml_doc.CreateAttribute("VALUE");
                        hh1 = new string[0];


                        hh1 = tod2md[3].Split(',');
                        if (hh1[0] != "")
                        {
                            attributetod1mdd1.Value = hh1[0];
                        }
                        else
                        {
                            attributetod1mdd1.Value = "0";
                        }

                        Temptod2md_h3.Attributes.Append(attributetod1mdd1);
                        h3rtc.AppendChild(Temptod2md_h3);
                        ///tod3md//
                        attributetod1mdd2 = xml_doc.CreateAttribute("OCCDATE");
                        hh1 = new string[0];


                        hh1 = tod3md[3].Split(',');
                        if (hh1[1] != "00/00/00 00:00:00")
                        {
                            attributetod1mdd2.Value = hh1[1];
                        }
                        else
                        {
                            attributetod1mdd2.Value = "00/00/00 00:00:00";
                        }

                        Temptod3md_h3.Attributes.Append(attributetod1mdd2);
                        attributeprmdtod121 = xml_doc.CreateAttribute("TOD");
                        attributeprmdtod121.Value = "3";
                        Temptod3md_h3.Attributes.Append(attributeprmdtod121);
                        attributetod1mdd21 = xml_doc.CreateAttribute("PARAMCODE");
                        attributetod1mdd21.Value = "P7-4-6-18-0";
                        Temptod3md_h3.Attributes.Append(attributetod1mdd21);
                        attributetod1mdd = xml_doc.CreateAttribute("UNIT");
                        attributetod1mdd.Value = "k";
                        Temptod3md_h3.Attributes.Append(attributetod1mdd);
                        attributetod1mdd1 = xml_doc.CreateAttribute("VALUE");
                        hh1 = new string[0];


                        hh1 = tod3md[3].Split(',');
                        if (hh1[0] != "")
                        {
                            attributetod1mdd1.Value = hh1[0];
                        }
                        else
                        {
                            attributetod1mdd1.Value = "0";
                        }

                        Temptod3md_h3.Attributes.Append(attributetod1mdd1);
                        h3rtc.AppendChild(Temptod3md_h3);
                        ///tod4h1//
                        attributetod1mdd2 = xml_doc.CreateAttribute("OCCDATE");
                        hh1 = new string[0];


                        hh1 = tod4md[3].Split(',');
                        if (hh1[1] != "00/00/00 00:00:00")
                        {
                            attributetod1mdd2.Value = hh1[1];
                        }
                        else
                        {
                            attributetod1mdd2.Value = "00/00/00 00:00:00";
                        }

                        Temptod4md_h3.Attributes.Append(attributetod1mdd2);
                        attributeprmdtod121 = xml_doc.CreateAttribute("TOD");
                        attributeprmdtod121.Value = "4";
                        Temptod4md_h3.Attributes.Append(attributeprmdtod121);
                        attributetod1mdd21 = xml_doc.CreateAttribute("PARAMCODE");
                        attributetod1mdd21.Value = "P7-4-6-18-0";
                        Temptod4md_h3.Attributes.Append(attributetod1mdd21);
                        attributetod1mdd = xml_doc.CreateAttribute("UNIT");
                        attributetod1mdd.Value = "k";
                        Temptod4md_h3.Attributes.Append(attributetod1mdd);
                        attributetod1mdd1 = xml_doc.CreateAttribute("VALUE");
                        hh1 = new string[0];


                        hh1 = tod4md[3].Split(',');
                        if (hh1[0] != "")
                        {
                            attributetod1mdd1.Value = hh1[0];
                        }
                        else
                        {
                            attributetod1mdd1.Value = "0";
                        }

                        Temptod4md_h3.Attributes.Append(attributetod1mdd1);
                        h3rtc.AppendChild(Temptod4md_h3);
                        ///tod5md//
                        attributetod1mdd2 = xml_doc.CreateAttribute("OCCDATE");
                        hh1 = new string[0];


                        hh1 = tod5md[3].Split(',');
                        if (hh1[1] != "00/00/00 00:00:00")
                        {
                            attributetod1mdd2.Value = hh1[1];
                        }
                        else
                        {
                            attributetod1mdd2.Value = "00/00/00 00:00:00";
                        }

                        Temptod5md_h3.Attributes.Append(attributetod1mdd2);
                        attributeprmdtod121 = xml_doc.CreateAttribute("TOD");
                        attributeprmdtod121.Value = "5";
                        Temptod5md_h3.Attributes.Append(attributeprmdtod121);
                        attributetod1mdd21 = xml_doc.CreateAttribute("PARAMCODE");
                        attributetod1mdd21.Value = "P7-4-6-18-0";
                        Temptod5md_h3.Attributes.Append(attributetod1mdd21);
                        attributetod1mdd = xml_doc.CreateAttribute("UNIT");
                        attributetod1mdd.Value = "k";
                        Temptod5md_h3.Attributes.Append(attributetod1mdd);
                        attributetod1mdd1 = xml_doc.CreateAttribute("VALUE");
                        hh1 = new string[0];


                        hh1 = tod5md[3].Split(',');
                        if (hh1[0] != "")
                        {
                            attributetod1mdd1.Value = hh1[0];
                        }
                        else
                        {
                            attributetod1mdd1.Value = "0";
                        }

                        Temptod5md_h3.Attributes.Append(attributetod1mdd1);
                        h3rtc.AppendChild(Temptod5md_h3);
                        ///tod6h1//
                        attributetod1mdd2 = xml_doc.CreateAttribute("OCCDATE");
                        hh1 = new string[0];


                        hh1 = tod6md[3].Split(',');
                        if (hh1[1] != "00/00/00 00:00:00")
                        {
                            attributetod1mdd2.Value = hh1[1];
                        }
                        else
                        {
                            attributetod1mdd2.Value = "00/00/00 00:00:00";
                        }

                        Temptod6md_h3.Attributes.Append(attributetod1mdd2);
                        attributeprmdtod121 = xml_doc.CreateAttribute("TOD");
                        attributeprmdtod121.Value = "6";
                        Temptod6md_h3.Attributes.Append(attributeprmdtod121);
                        attributetod1mdd21 = xml_doc.CreateAttribute("PARAMCODE");
                        attributetod1mdd21.Value = "P7-4-6-18-0";
                        Temptod6md_h3.Attributes.Append(attributetod1mdd21);
                        attributetod1mdd = xml_doc.CreateAttribute("UNIT");
                        attributetod1mdd.Value = "k";
                        Temptod6md_h3.Attributes.Append(attributetod1mdd);
                        attributetod1mdd1 = xml_doc.CreateAttribute("VALUE");
                        hh1 = new string[0];


                        hh1 = tod6md[3].Split(',');
                        if (hh1[0] != "")
                        {
                            attributetod1mdd1.Value = hh1[0];
                        }
                        else
                        {
                            attributetod1mdd1.Value = "0";
                        }

                        Temptod6md_h3.Attributes.Append(attributetod1mdd1);
                        h3rtc.AppendChild(Temptod6md_h3);
                    }
                    //d3-04//
                    if (md.Length > 4 && md[4] != "")
                    {
                        attributert = xml_doc.CreateAttribute("DATETIME");
                        hh1 = new string[0];


                        hh1 = md[3].Split(',');
                        if (hh1[1] != "00/00/00 00:00:00")
                        {
                            attributert.Value = hh1[1];
                        }
                        else
                        {
                            attributert.Value = "00/00/00 00:00:00";
                        }
                        // attributert.Value = md[3].Substring(h, 8) + "00:00"; ;
                        h4rtc.Attributes.Append(attributert);
                        attribute1rt = xml_doc.CreateAttribute("MECHANSIM");
                        attribute1rt.Value = "AUTO";
                        h4rtc.Attributes.Append(attribute1rt);

                        //Meter31.AppendChild(prsntrtc);
                        Meter31.AppendChild(h4rtc);
                        attributert2 = xml_doc.CreateAttribute("DATETIME");
                        hh1 = new string[0];


                        hh1 = md[4].Split(',');
                        if (hh1[1] != "00/00/00 00:00:00")
                        {
                            attributert2.Value = hh1[1];
                        }
                        else
                        {
                            attributert2.Value = "00/00/00 00:00:00";
                        }
                        //  attributert2.Value = md[4].Substring(h, 8) + "00:00"; ;
                        h4rtc2.Attributes.Append(attributert2);
                        attribute1rt2 = xml_doc.CreateAttribute("MECHANSIM");
                        attribute1rt2.Value = "AUTO";
                        h4rtc2.Attributes.Append(attribute1rt2);
                        h4rtc.AppendChild(h4rtc2);

                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P7-1-5-0-0";
                        TempkWh_H4.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "k";
                        TempkWh_H4.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        if (kwh[4].Length > 0 && kwh[4] != "")
                        {
                            attributeprkwh1.Value = kwh[4];
                        }
                        else
                        {
                            attributeprkwh1.Value = "0.00";
                        }
                        TempkWh_H4.Attributes.Append(attributeprkwh1);
                        h4rtc.AppendChild(TempkWh_H4);
                        ///tod1kwh
                        attributeprkwhtod121 = xml_doc.CreateAttribute("TOD");
                        attributeprkwhtod121.Value = "1";
                        Temptod1kwh_h4.Attributes.Append(attributeprkwhtod121);
                        attributeprkwhtod12 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwhtod12.Value = "P7-1-18-0-0";
                        Temptod1kwh_h4.Attributes.Append(attributeprkwhtod12);
                        attributeprkwhtod1 = xml_doc.CreateAttribute("UNIT");
                        attributeprkwhtod1.Value = "k";
                        Temptod1kwh_h4.Attributes.Append(attributeprkwhtod1);
                        attributeprkwhtod11 = xml_doc.CreateAttribute("VALUE");
                        if (tod1kwh[4].Length > 0 && tod1kwh[4] != "")
                        {
                            attributeprkwhtod11.Value = tod1kwh[4];
                        }
                        else
                        {
                            attributeprkwhtod11.Value = "0.00";
                        }
                        Temptod1kwh_h4.Attributes.Append(attributeprkwhtod11);
                        h4rtc.AppendChild(Temptod1kwh_h4);
                        ///tod2kwh
                        attributeprkwhtod121 = xml_doc.CreateAttribute("TOD");
                        attributeprkwhtod121.Value = "2";
                        Temptod2kwh_h4.Attributes.Append(attributeprkwhtod121);
                        attributeprkwhtod12 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwhtod12.Value = "P7-1-18-0-0";
                        Temptod2kwh_h4.Attributes.Append(attributeprkwhtod12);
                        attributeprkwhtod1 = xml_doc.CreateAttribute("UNIT");
                        attributeprkwhtod1.Value = "k";
                        Temptod2kwh_h4.Attributes.Append(attributeprkwhtod1);
                        attributeprkwhtod11 = xml_doc.CreateAttribute("VALUE");
                        if (tod2kwh[4].Length > 0 && tod2kwh[4] != "")
                        {
                            attributeprkwhtod11.Value = tod2kwh[4];
                        }
                        else
                        {
                            attributeprkwhtod11.Value = "0.00";
                        }
                        Temptod2kwh_h4.Attributes.Append(attributeprkwhtod11);
                        h4rtc.AppendChild(Temptod2kwh_h4);
                        ///tod3kwh//
                        attributeprkwhtod121 = xml_doc.CreateAttribute("TOD");
                        attributeprkwhtod121.Value = "3";
                        Temptod3kwh_h4.Attributes.Append(attributeprkwhtod121);
                        attributeprkwhtod12 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwhtod12.Value = "P7-1-18-0-0";
                        Temptod3kwh_h4.Attributes.Append(attributeprkwhtod12);
                        attributeprkwhtod1 = xml_doc.CreateAttribute("UNIT");
                        attributeprkwhtod1.Value = "k";
                        Temptod3kwh_h4.Attributes.Append(attributeprkwhtod1);
                        attributeprkwhtod11 = xml_doc.CreateAttribute("VALUE");
                        if (tod3kwh[4].Length > 0 && tod3kwh[4] != "")
                        {
                            attributeprkwhtod11.Value = tod3kwh[4];
                        }
                        else
                        {
                            attributeprkwhtod11.Value = "0.00";
                        }
                        Temptod3kwh_h4.Attributes.Append(attributeprkwhtod11);
                        h4rtc.AppendChild(Temptod3kwh_h4);
                        ///tod4kwh
                        attributeprkwhtod121 = xml_doc.CreateAttribute("TOD");
                        attributeprkwhtod121.Value = "2";
                        Temptod4kwh_h4.Attributes.Append(attributeprkwhtod121);
                        attributeprkwhtod12 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwhtod12.Value = "P7-1-18-0-0";
                        Temptod4kwh_h4.Attributes.Append(attributeprkwhtod12);
                        attributeprkwhtod1 = xml_doc.CreateAttribute("UNIT");
                        attributeprkwhtod1.Value = "k";
                        Temptod4kwh_h4.Attributes.Append(attributeprkwhtod1);
                        attributeprkwhtod11 = xml_doc.CreateAttribute("VALUE");
                        if (tod4kwh[4].Length > 0 && tod4kwh[4] != "")
                        {
                            attributeprkwhtod11.Value = tod4kwh[4];
                        }
                        else
                        {
                            attributeprkwhtod11.Value = "0.00";
                        }
                        Temptod4kwh_h4.Attributes.Append(attributeprkwhtod11);
                        h4rtc.AppendChild(Temptod4kwh_h4);
                        //tod5kwh//
                        attributeprkwhtod121 = xml_doc.CreateAttribute("TOD");
                        attributeprkwhtod121.Value = "5";
                        Temptod5kwh_h4.Attributes.Append(attributeprkwhtod121);
                        attributeprkwhtod12 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwhtod12.Value = "P7-1-18-0-0";
                        Temptod5kwh_h4.Attributes.Append(attributeprkwhtod12);
                        attributeprkwhtod1 = xml_doc.CreateAttribute("UNIT");
                        attributeprkwhtod1.Value = "k";
                        Temptod5kwh_h4.Attributes.Append(attributeprkwhtod1);
                        attributeprkwhtod11 = xml_doc.CreateAttribute("VALUE");
                        if (tod5kwh[4].Length > 0 && tod5kwh[4] != "")
                        {
                            attributeprkwhtod11.Value = tod5kwh[4];
                        }
                        else
                        {
                            attributeprkwhtod11.Value = "0.00";
                        }
                        Temptod5kwh_h4.Attributes.Append(attributeprkwhtod11);
                        h4rtc.AppendChild(Temptod5kwh_h4);
                        ///tod6kwh
                        attributeprkwhtod121 = xml_doc.CreateAttribute("TOD");
                        attributeprkwhtod121.Value = "6";
                        Temptod6kwh_h4.Attributes.Append(attributeprkwhtod121);
                        attributeprkwhtod12 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwhtod12.Value = "P7-1-18-0-0";
                        Temptod6kwh_h4.Attributes.Append(attributeprkwhtod12);
                        attributeprkwhtod1 = xml_doc.CreateAttribute("UNIT");
                        attributeprkwhtod1.Value = "k";
                        Temptod6kwh_h4.Attributes.Append(attributeprkwhtod1);
                        attributeprkwhtod11 = xml_doc.CreateAttribute("VALUE");
                        if (tod6kwh[4].Length > 0 && tod6kwh[4] != "")
                        {
                            attributeprkwhtod11.Value = tod6kwh[4];
                        }
                        else
                        {
                            attributeprkwhtod11.Value = "0.00";
                        }
                        Temptod6kwh_h4.Attributes.Append(attributeprkwhtod11);
                        h4rtc.AppendChild(Temptod6kwh_h4);
                        ///h1md
                        attributeprmdd2 = xml_doc.CreateAttribute("OCCDATE");
                        hh1 = new string[0];


                        hh1 = md[4].Split(',');
                        if (hh1[0] != "")
                        {
                            attributeprmdd2.Value = hh1[0];
                        }
                        else
                        {
                            attributeprmdd2.Value = "0";
                        }

                        Tempmd_H4.Attributes.Append(attributeprmdd2);
                        attributeprmd2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprmd2.Value = "P7-4-6-18-0";
                        Tempmd_H4.Attributes.Append(attributeprmd2);
                        attributeprmd = xml_doc.CreateAttribute("UNIT");
                        attributeprmd.Value = "k";
                        Tempmd_H4.Attributes.Append(attributeprmd);
                        attributeprmd1 = xml_doc.CreateAttribute("VALUE");
                        hh1 = new string[0];


                        hh1 = md[4].Split(',');
                        if (hh1[1] != "00/00/00 00:00:00")
                        {
                            attributeprmd1.Value = hh1[1];
                        }
                        else
                        {
                            attributeprmd1.Value = "00/00/00 00:00:00";
                        }

                        Tempmd_H4.Attributes.Append(attributeprmd1);
                        h4rtc.AppendChild(Tempmd_H4);
                        //tod1md//
                        attributetod1mdd2 = xml_doc.CreateAttribute("OCCDATE");
                        hh1 = new string[0];


                        hh1 = tod1md[4].Split(',');
                        if (hh1[1] != "00/00/00 00:00:00")
                        {
                            attributetod1mdd2.Value = hh1[1];
                        }
                        else
                        {
                            attributetod1mdd2.Value = "00/00/00 00:00:00";
                        }

                        Temptod1md_h4.Attributes.Append(attributetod1mdd2);
                        attributeprmdtod121 = xml_doc.CreateAttribute("TOD");
                        attributeprmdtod121.Value = "1";
                        Temptod1md_h4.Attributes.Append(attributeprmdtod121);
                        attributetod1mdd21 = xml_doc.CreateAttribute("PARAMCODE");
                        attributetod1mdd21.Value = "P7-4-6-18-0";
                        Temptod1md_h4.Attributes.Append(attributetod1mdd21);
                        attributetod1mdd = xml_doc.CreateAttribute("UNIT");
                        attributetod1mdd.Value = "k";
                        Temptod1md_h4.Attributes.Append(attributetod1mdd);
                        attributetod1mdd1 = xml_doc.CreateAttribute("VALUE");
                        hh1 = new string[0];


                        hh1 = tod1md[4].Split(',');
                        if (hh1[0] != "")
                        {
                            attributetod1mdd1.Value = hh1[0];
                        }
                        else
                        {
                            attributetod1mdd1.Value = "0";
                        }

                        Temptod1md_h4.Attributes.Append(attributetod1mdd1);
                        h4rtc.AppendChild(Temptod1md_h4);
                        ///tod2h1//
                        attributetod1mdd2 = xml_doc.CreateAttribute("OCCDATE");
                        hh1 = new string[0];


                        hh1 = tod2md[4].Split(',');
                        if (hh1[1] != "00/00/00 00:00:00")
                        {
                            attributetod1mdd2.Value = hh1[1];
                        }
                        else
                        {
                            attributetod1mdd2.Value = "00/00/00 00:00:00";
                        }

                        Temptod2md_h4.Attributes.Append(attributetod1mdd2);
                        attributeprmdtod121 = xml_doc.CreateAttribute("TOD");
                        attributeprmdtod121.Value = "2";
                        Temptod2md_h4.Attributes.Append(attributeprmdtod121);
                        attributetod1mdd21 = xml_doc.CreateAttribute("PARAMCODE");
                        attributetod1mdd21.Value = "P7-4-6-18-0";
                        Temptod2md_h4.Attributes.Append(attributetod1mdd21);
                        attributetod1mdd = xml_doc.CreateAttribute("UNIT");
                        attributetod1mdd.Value = "k";
                        Temptod2md_h4.Attributes.Append(attributetod1mdd);
                        attributetod1mdd1 = xml_doc.CreateAttribute("VALUE");
                        hh1 = new string[0];


                        hh1 = tod2md[4].Split(',');
                        if (hh1[0] != "00/00/00 00:00:00")
                        {
                            attributetod1mdd1.Value = hh1[0];
                        }
                        else
                        {
                            attributetod1mdd1.Value = "0";
                        }

                        Temptod2md_h4.Attributes.Append(attributetod1mdd1);
                        h4rtc.AppendChild(Temptod2md_h4);
                        ///tod3md///
                        attributetod1mdd2 = xml_doc.CreateAttribute("OCCDATE");
                        hh1 = new string[0];


                        hh1 = tod2md[4].Split(',');
                        if (hh1[1] != "00/00/00 00:00:00")
                        {
                            attributetod1mdd2.Value = hh1[1];
                        }
                        else
                        {
                            attributetod1mdd2.Value = "00/00/00 00:00:00";
                        }

                        Temptod3md_h4.Attributes.Append(attributetod1mdd2);
                        attributeprmdtod121 = xml_doc.CreateAttribute("TOD");
                        attributeprmdtod121.Value = "3";
                        Temptod3md_h4.Attributes.Append(attributeprmdtod121);
                        attributetod1mdd21 = xml_doc.CreateAttribute("PARAMCODE");
                        attributetod1mdd21.Value = "P7-4-6-18-0";
                        Temptod3md_h4.Attributes.Append(attributetod1mdd21);
                        attributetod1mdd = xml_doc.CreateAttribute("UNIT");
                        attributetod1mdd.Value = "k";
                        Temptod3md_h4.Attributes.Append(attributetod1mdd);
                        attributetod1mdd1 = xml_doc.CreateAttribute("VALUE");
                        hh1 = new string[0];


                        hh1 = tod3md[4].Split(',');
                        if (hh1[0] != "")
                        {
                            attributetod1mdd1.Value = hh1[0];
                        }
                        else
                        {
                            attributetod1mdd1.Value = "0";
                        }

                        Temptod3md_h4.Attributes.Append(attributetod1mdd1);
                        h4rtc.AppendChild(Temptod3md_h4);
                        ///tod4h1//
                        attributetod1mdd2 = xml_doc.CreateAttribute("OCCDATE");
                        hh1 = new string[0];


                        hh1 = tod4md[4].Split(',');
                        if (hh1[1] != "00/00/00 00:00:00")
                        {
                            attributetod1mdd2.Value = hh1[1];
                        }
                        else
                        {
                            attributetod1mdd2.Value = "00/00/00 00:00:00";
                        }

                        Temptod4md_h4.Attributes.Append(attributetod1mdd2);
                        attributeprmdtod121 = xml_doc.CreateAttribute("TOD");
                        attributeprmdtod121.Value = "4";
                        Temptod4md_h4.Attributes.Append(attributeprmdtod121);
                        attributetod1mdd21 = xml_doc.CreateAttribute("PARAMCODE");
                        attributetod1mdd21.Value = "P7-4-6-18-0";
                        Temptod4md_h4.Attributes.Append(attributetod1mdd21);
                        attributetod1mdd = xml_doc.CreateAttribute("UNIT");
                        attributetod1mdd.Value = "k";
                        Temptod4md_h4.Attributes.Append(attributetod1mdd);
                        attributetod1mdd1 = xml_doc.CreateAttribute("VALUE");
                        hh1 = new string[0];


                        hh1 = tod4md[4].Split(',');
                        if (hh1[0] != "")
                        {
                            attributetod1mdd1.Value = hh1[0];
                        }
                        else
                        {
                            attributetod1mdd1.Value = "0";
                        }

                        Temptod4md_h4.Attributes.Append(attributetod1mdd1);
                        h4rtc.AppendChild(Temptod4md_h4);
                        ///tod5md//
                        attributetod1mdd2 = xml_doc.CreateAttribute("OCCDATE");
                        hh1 = new string[0];


                        hh1 = tod5md[4].Split(',');
                        if (hh1[1] != "00/00/00 00:00:00")
                        {
                            attributetod1mdd2.Value = hh1[1];
                        }
                        else
                        {
                            attributetod1mdd2.Value = "00/00/00 00:00:00";
                        }

                        Temptod5md_h4.Attributes.Append(attributetod1mdd2);
                        attributeprmdtod121 = xml_doc.CreateAttribute("TOD");
                        attributeprmdtod121.Value = "5";
                        Temptod5md_h4.Attributes.Append(attributeprmdtod121);
                        attributetod1mdd21 = xml_doc.CreateAttribute("PARAMCODE");
                        attributetod1mdd21.Value = "P7-4-6-18-0";
                        Temptod5md_h4.Attributes.Append(attributetod1mdd21);
                        attributetod1mdd = xml_doc.CreateAttribute("UNIT");
                        attributetod1mdd.Value = "k";
                        Temptod5md_h4.Attributes.Append(attributetod1mdd);
                        attributetod1mdd1 = xml_doc.CreateAttribute("VALUE");
                        hh1 = new string[0];


                        hh1 = tod5md[4].Split(',');
                        if (hh1[0] != "")
                        {
                            attributetod1mdd1.Value = hh1[0];
                        }
                        else
                        {
                            attributetod1mdd1.Value = "0";
                        }

                        Temptod5md_h4.Attributes.Append(attributetod1mdd1);
                        h4rtc.AppendChild(Temptod5md_h4);
                        ///tod6h1//
                        attributetod1mdd2 = xml_doc.CreateAttribute("OCCDATE");
                        hh1 = new string[0];


                        hh1 = tod6md[4].Split(',');
                        if (hh1[1] != "00/00/00 00:00:00")
                        {
                            attributetod1mdd2.Value = hh1[1];
                        }
                        else
                        {
                            attributetod1mdd2.Value = "00/00/00 00:00:00";
                        }

                        Temptod6md_h4.Attributes.Append(attributetod1mdd2);
                        attributeprmdtod121 = xml_doc.CreateAttribute("TOD");
                        attributeprmdtod121.Value = "6";
                        Temptod6md_h4.Attributes.Append(attributeprmdtod121);
                        attributetod1mdd21 = xml_doc.CreateAttribute("PARAMCODE");
                        attributetod1mdd21.Value = "P7-4-6-18-0";
                        Temptod6md_h4.Attributes.Append(attributetod1mdd21);
                        attributetod1mdd = xml_doc.CreateAttribute("UNIT");
                        attributetod1mdd.Value = "k";
                        Temptod6md_h4.Attributes.Append(attributetod1mdd);
                        attributetod1mdd1 = xml_doc.CreateAttribute("VALUE");
                        hh1 = new string[0];


                        hh1 = tod6md[4].Split(',');
                        if (hh1[0] != "")
                        {
                            attributetod1mdd1.Value = hh1[0];
                        }
                        else
                        {
                            attributetod1mdd1.Value = "0";
                        }

                        Temptod6md_h4.Attributes.Append(attributetod1mdd1);
                        h4rtc.AppendChild(Temptod6md_h4);
                    }
                    ///d3-05//
                    if (md.Length > 5 && md[5] != "")
                    {
                        attributert = xml_doc.CreateAttribute("DATETIME");
                        hh1 = new string[0];


                        hh1 = md[4].Split(',');
                        if (hh1[1] != "00/00/00 00:00:00")
                        {
                            attributert.Value = hh1[1];
                        }
                        else
                        {
                            attributert.Value = "00/00/00 00:00:00";
                        }
                        // attributert.Value = md[4].Substring(h, 8) + "00:00"; ;
                        h5rtc.Attributes.Append(attributert);
                        attribute1rt = xml_doc.CreateAttribute("MECHANSIM");
                        attribute1rt.Value = "AUTO";
                        h5rtc.Attributes.Append(attribute1rt);
                        //Meter31.AppendChild(prsntrtc);
                        Meter31.AppendChild(h5rtc);
                        attributert2 = xml_doc.CreateAttribute("DATETIME");
                        hh1 = new string[0];


                        hh1 = md[5].Split(',');
                        if (hh1[1] != "00/00/00 00:00:00")
                        {
                            attributert2.Value = hh1[1];
                        }
                        else
                        {
                            attributert2.Value = "00/00/00 00:00:00";
                        }
                        //  attributert2.Value = md[5].Substring(h, 8) + "00:00"; ;
                        h5rtc2.Attributes.Append(attributert2);
                        attribute1rt2 = xml_doc.CreateAttribute("MECHANSIM");
                        attribute1rt2.Value = "AUTO";
                        h5rtc2.Attributes.Append(attribute1rt2);
                        h5rtc.AppendChild(h5rtc2);

                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P7-1-5-0-0";
                        TempkWh_H5.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "k";
                        TempkWh_H5.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        if (kwh[5].Length > 0 && kwh[5] != "")
                        {
                            attributeprkwh1.Value = kwh[5];
                        }
                        else
                        {
                            attributeprkwh1.Value = "0.00";
                        }
                        TempkWh_H5.Attributes.Append(attributeprkwh1);
                        h5rtc.AppendChild(TempkWh_H5);
                        ///tod1kwh
                        attributeprkwhtod121 = xml_doc.CreateAttribute("TOD");
                        attributeprkwhtod121.Value = "1";
                        Temptod1kwh_h5.Attributes.Append(attributeprkwhtod121);
                        attributeprkwhtod12 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwhtod12.Value = "P7-1-18-0-0";
                        Temptod1kwh_h5.Attributes.Append(attributeprkwhtod12);
                        attributeprkwhtod1 = xml_doc.CreateAttribute("UNIT");
                        attributeprkwhtod1.Value = "k";
                        Temptod1kwh_h5.Attributes.Append(attributeprkwhtod1);
                        attributeprkwhtod11 = xml_doc.CreateAttribute("VALUE");
                        if (tod1kwh[5].Length > 0 && tod1kwh[5] != "")
                        {
                            attributeprkwhtod11.Value = tod1kwh[5];
                        }
                        else
                        {
                            attributeprkwhtod11.Value = "0.00";
                        }
                        Temptod1kwh_h5.Attributes.Append(attributeprkwhtod11);
                        h5rtc.AppendChild(Temptod1kwh_h5);
                        ///tod2kwh
                        attributeprkwhtod121 = xml_doc.CreateAttribute("TOD");
                        attributeprkwhtod121.Value = "2";
                        Temptod2kwh_h5.Attributes.Append(attributeprkwhtod121);
                        attributeprkwhtod12 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwhtod12.Value = "P7-1-18-0-0";
                        Temptod2kwh_h5.Attributes.Append(attributeprkwhtod12);
                        attributeprkwhtod1 = xml_doc.CreateAttribute("UNIT");
                        attributeprkwhtod1.Value = "k";
                        Temptod2kwh_h5.Attributes.Append(attributeprkwhtod1);
                        attributeprkwhtod11 = xml_doc.CreateAttribute("VALUE");
                        if (tod2kwh[5].Length > 0 && tod2kwh[5] != "")
                        {
                            attributeprkwhtod11.Value = tod2kwh[5];
                        }
                        else
                        {
                            attributeprkwhtod11.Value = "0.00";
                        }
                        Temptod2kwh_h5.Attributes.Append(attributeprkwhtod11);
                        h5rtc.AppendChild(Temptod2kwh_h5);
                        ///tod3kwh
                        attributeprkwhtod121 = xml_doc.CreateAttribute("TOD");
                        attributeprkwhtod121.Value = "3";
                        Temptod3kwh_h5.Attributes.Append(attributeprkwhtod121);
                        attributeprkwhtod12 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwhtod12.Value = "P7-1-18-0-0";
                        Temptod3kwh_h5.Attributes.Append(attributeprkwhtod12);
                        attributeprkwhtod1 = xml_doc.CreateAttribute("UNIT");
                        attributeprkwhtod1.Value = "k";
                        Temptod3kwh_h5.Attributes.Append(attributeprkwhtod1);
                        attributeprkwhtod11 = xml_doc.CreateAttribute("VALUE");
                        if (tod3kwh[5].Length > 0 && tod3kwh[5] != "")
                        {
                            attributeprkwhtod11.Value = tod3kwh[5];
                        }
                        else
                        {
                            attributeprkwhtod11.Value = "0.00";
                        }
                        Temptod3kwh_h5.Attributes.Append(attributeprkwhtod11);
                        h5rtc.AppendChild(Temptod3kwh_h5);
                        ///tod4kwh
                        attributeprkwhtod121 = xml_doc.CreateAttribute("TOD");
                        attributeprkwhtod121.Value = "4";
                        Temptod4kwh_h5.Attributes.Append(attributeprkwhtod121);
                        attributeprkwhtod12 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwhtod12.Value = "P7-1-18-0-0";
                        Temptod4kwh_h5.Attributes.Append(attributeprkwhtod12);
                        attributeprkwhtod1 = xml_doc.CreateAttribute("UNIT");
                        attributeprkwhtod1.Value = "k";
                        Temptod4kwh_h5.Attributes.Append(attributeprkwhtod1);
                        attributeprkwhtod11 = xml_doc.CreateAttribute("VALUE");
                        if (tod4kwh[5].Length > 0 && tod4kwh[5] != "")
                        {
                            attributeprkwhtod11.Value = tod4kwh[5];
                        }
                        else
                        {
                            attributeprkwhtod11.Value = "0.00";
                        }
                        Temptod4kwh_h5.Attributes.Append(attributeprkwhtod11);
                        h5rtc.AppendChild(Temptod4kwh_h5);
                        ///tod5kwh
                        attributeprkwhtod121 = xml_doc.CreateAttribute("TOD");
                        attributeprkwhtod121.Value = "5";
                        Temptod5kwh_h5.Attributes.Append(attributeprkwhtod121);
                        attributeprkwhtod12 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwhtod12.Value = "P7-1-18-0-0";
                        Temptod5kwh_h5.Attributes.Append(attributeprkwhtod12);
                        attributeprkwhtod1 = xml_doc.CreateAttribute("UNIT");
                        attributeprkwhtod1.Value = "k";
                        Temptod5kwh_h5.Attributes.Append(attributeprkwhtod1);
                        attributeprkwhtod11 = xml_doc.CreateAttribute("VALUE");
                        if (tod5kwh[5].Length > 0 && tod5kwh[5] != "")
                        {
                            attributeprkwhtod11.Value = tod5kwh[5];
                        }
                        else
                        {
                            attributeprkwhtod11.Value = "0.00";
                        }
                        Temptod5kwh_h5.Attributes.Append(attributeprkwhtod11);
                        h5rtc.AppendChild(Temptod5kwh_h5);
                        ///tod6kwh
                        attributeprkwhtod121 = xml_doc.CreateAttribute("TOD");
                        attributeprkwhtod121.Value = "6";
                        Temptod6kwh_h5.Attributes.Append(attributeprkwhtod121);
                        attributeprkwhtod12 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwhtod12.Value = "P7-1-18-0-0";
                        Temptod6kwh_h5.Attributes.Append(attributeprkwhtod12);
                        attributeprkwhtod1 = xml_doc.CreateAttribute("UNIT");
                        attributeprkwhtod1.Value = "k";
                        Temptod6kwh_h5.Attributes.Append(attributeprkwhtod1);
                        attributeprkwhtod11 = xml_doc.CreateAttribute("VALUE");
                        if (tod6kwh[5].Length > 0 && tod6kwh[5] != "")
                        {
                            attributeprkwhtod11.Value = tod6kwh[5];
                        }
                        else
                        {
                            attributeprkwhtod11.Value = "0.00";
                        }
                        Temptod6kwh_h5.Attributes.Append(attributeprkwhtod11);
                        h5rtc.AppendChild(Temptod6kwh_h5);
                        ///h1md
                        attributeprmdd2 = xml_doc.CreateAttribute("OCCDATE");
                        hh1 = new string[0];


                        hh1 = md[5].Split(',');
                        if (hh1[1] != "00/00/00 00:00:00")
                        {
                            attributeprmdd2.Value = hh1[1];
                        }
                        else
                        {
                            attributeprmdd2.Value = "00/00/00 00:00:00";
                        }

                        Tempmd_H5.Attributes.Append(attributeprmdd2);
                        attributeprmd2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprmd2.Value = "P7-4-6-18-0";
                        Tempmd_H5.Attributes.Append(attributeprmd2);
                        attributeprmd = xml_doc.CreateAttribute("UNIT");
                        attributeprmd.Value = "k";
                        Tempmd_H5.Attributes.Append(attributeprmd);
                        attributeprmd1 = xml_doc.CreateAttribute("VALUE");
                        hh1 = new string[0];


                        hh1 = md[5].Split(',');
                        if (hh1[0] != "")
                        {
                            attributeprmd1.Value = hh1[0];
                        }
                        else
                        {
                            attributeprmd1.Value = "0";
                        }

                        Tempmd_H5.Attributes.Append(attributeprmd1);
                        h5rtc.AppendChild(Tempmd_H5);
                        //tod1md//
                        attributetod1mdd2 = xml_doc.CreateAttribute("OCCDATE");
                        hh1 = new string[0];


                        hh1 = tod1md[5].Split(',');
                        if (hh1[1] != "00/00/00 00:00:00")
                        {
                            attributetod1mdd2.Value = hh1[1];
                        }
                        else
                        {
                            attributetod1mdd2.Value = "00/00/00 00:00:00";
                        }

                        Temptod1md_h5.Attributes.Append(attributetod1mdd2);
                        attributeprmdtod121 = xml_doc.CreateAttribute("TOD");
                        attributeprmdtod121.Value = "1";
                        Temptod1md_h5.Attributes.Append(attributeprmdtod121);
                        attributetod1mdd21 = xml_doc.CreateAttribute("PARAMCODE");
                        attributetod1mdd21.Value = "P7-4-6-18-0";
                        Temptod1md_h5.Attributes.Append(attributetod1mdd21);
                        attributetod1mdd = xml_doc.CreateAttribute("UNIT");
                        attributetod1mdd.Value = "k";
                        Temptod1md_h5.Attributes.Append(attributetod1mdd);
                        attributetod1mdd1 = xml_doc.CreateAttribute("VALUE");
                        hh1 = new string[0];


                        hh1 = tod1md[5].Split(',');
                        if (hh1[0] != "")
                        {
                            attributetod1mdd1.Value = hh1[0];
                        }
                        else
                        {
                            attributetod1mdd1.Value = "0";
                        }

                        Temptod1md_h5.Attributes.Append(attributetod1mdd1);
                        h5rtc.AppendChild(Temptod1md_h5);
                        ///tod2h1//
                        attributetod1mdd2 = xml_doc.CreateAttribute("OCCDATE");
                        hh1 = new string[0];


                        hh1 = tod2md[5].Split(',');
                        if (hh1[1] != "00/00/00 00:00:00")
                        {
                            attributetod1mdd2.Value = hh1[1];
                        }
                        else
                        {
                            attributetod1mdd2.Value = "00/00/00 00:00:00";
                        }

                        Temptod2md_h5.Attributes.Append(attributetod1mdd2);
                        attributeprmdtod121 = xml_doc.CreateAttribute("TOD");
                        attributeprmdtod121.Value = "2";
                        Temptod2md_h5.Attributes.Append(attributeprmdtod121);
                        attributetod1mdd21 = xml_doc.CreateAttribute("PARAMCODE");
                        attributetod1mdd21.Value = "P7-4-6-18-0";
                        Temptod2md_h5.Attributes.Append(attributetod1mdd21);
                        attributetod1mdd = xml_doc.CreateAttribute("UNIT");
                        attributetod1mdd.Value = "k";
                        Temptod2md_h5.Attributes.Append(attributetod1mdd);
                        attributetod1mdd1 = xml_doc.CreateAttribute("VALUE");
                        hh1 = new string[0];


                        hh1 = tod2md[5].Split(',');
                        if (hh1[0] != "00/00/00 00:00:00")
                        {
                            attributetod1mdd1.Value = hh1[0];
                        }
                        else
                        {
                            attributetod1mdd1.Value = "0";
                        }

                        Temptod2md_h5.Attributes.Append(attributetod1mdd1);
                        h5rtc.AppendChild(Temptod2md_h5);
                        //tod3md//
                        attributetod1mdd2 = xml_doc.CreateAttribute("OCCDATE");
                        hh1 = new string[0];


                        hh1 = tod3md[5].Split(',');
                        if (hh1[1] != "00/00/00 00:00:00")
                        {
                            attributetod1mdd2.Value = hh1[1];
                        }
                        else
                        {
                            attributetod1mdd2.Value = "00/00/00 00:00:00";
                        }

                        Temptod3md_h5.Attributes.Append(attributetod1mdd2);
                        attributeprmdtod121 = xml_doc.CreateAttribute("TOD");
                        attributeprmdtod121.Value = "3";
                        Temptod3md_h5.Attributes.Append(attributeprmdtod121);
                        attributetod1mdd21 = xml_doc.CreateAttribute("PARAMCODE");
                        attributetod1mdd21.Value = "P7-4-6-18-0";
                        Temptod3md_h5.Attributes.Append(attributetod1mdd21);
                        attributetod1mdd = xml_doc.CreateAttribute("UNIT");
                        attributetod1mdd.Value = "k";
                        Temptod3md_h5.Attributes.Append(attributetod1mdd);
                        attributetod1mdd1 = xml_doc.CreateAttribute("VALUE");
                        hh1 = new string[0];


                        hh1 = tod3md[5].Split(',');
                        if (hh1[0] != "")
                        {
                            attributetod1mdd1.Value = hh1[0];
                        }
                        else
                        {
                            attributetod1mdd1.Value = "0";
                        }

                        Temptod3md_h5.Attributes.Append(attributetod1mdd1);
                        h5rtc.AppendChild(Temptod3md_h5);
                        ///tod4h1//
                        attributetod1mdd2 = xml_doc.CreateAttribute("OCCDATE");
                        hh1 = new string[0];


                        hh1 = tod4md[5].Split(',');
                        if (hh1[1] != "00/00/00 00:00:00")
                        {
                            attributetod1mdd2.Value = hh1[1];
                        }
                        else
                        {
                            attributetod1mdd2.Value = "00/00/00 00:00:00";
                        }

                        Temptod4md_h5.Attributes.Append(attributetod1mdd2);
                        attributeprmdtod121 = xml_doc.CreateAttribute("TOD");
                        attributeprmdtod121.Value = "4";
                        Temptod4md_h5.Attributes.Append(attributeprmdtod121);
                        attributetod1mdd21 = xml_doc.CreateAttribute("PARAMCODE");
                        attributetod1mdd21.Value = "P7-4-6-18-0";
                        Temptod4md_h5.Attributes.Append(attributetod1mdd21);
                        attributetod1mdd = xml_doc.CreateAttribute("UNIT");
                        attributetod1mdd.Value = "k";
                        Temptod4md_h5.Attributes.Append(attributetod1mdd);
                        attributetod1mdd1 = xml_doc.CreateAttribute("VALUE");
                        hh1 = new string[0];


                        hh1 = tod4md[5].Split(',');
                        if (hh1[0] != "")
                        {
                            attributetod1mdd1.Value = hh1[0];
                        }
                        else
                        {
                            attributetod1mdd1.Value = "0";
                        }

                        Temptod4md_h5.Attributes.Append(attributetod1mdd1);
                        h5rtc.AppendChild(Temptod4md_h5);
                        //tod5md//
                        attributetod1mdd2 = xml_doc.CreateAttribute("OCCDATE");
                        hh1 = new string[0];


                        hh1 = tod5md[5].Split(',');
                        if (hh1[1] != "00/00/00 00:00:00")
                        {
                            attributetod1mdd2.Value = hh1[1];
                        }
                        else
                        {
                            attributetod1mdd2.Value = "00/00/00 00:00:00";
                        }

                        Temptod5md_h5.Attributes.Append(attributetod1mdd2);
                        attributeprmdtod121 = xml_doc.CreateAttribute("TOD");
                        attributeprmdtod121.Value = "5";
                        Temptod5md_h5.Attributes.Append(attributeprmdtod121);
                        attributetod1mdd21 = xml_doc.CreateAttribute("PARAMCODE");
                        attributetod1mdd21.Value = "P7-4-6-18-0";
                        Temptod5md_h5.Attributes.Append(attributetod1mdd21);
                        attributetod1mdd = xml_doc.CreateAttribute("UNIT");
                        attributetod1mdd.Value = "k";
                        Temptod5md_h5.Attributes.Append(attributetod1mdd);
                        attributetod1mdd1 = xml_doc.CreateAttribute("VALUE");
                        hh1 = new string[0];


                        hh1 = tod5md[5].Split(',');
                        if (hh1[0] != "")
                        {
                            attributetod1mdd1.Value = hh1[0];
                        }
                        else
                        {
                            attributetod1mdd1.Value = "0";
                        }

                        Temptod5md_h5.Attributes.Append(attributetod1mdd1);
                        h5rtc.AppendChild(Temptod5md_h5);
                        ///tod6h1//
                        attributetod1mdd2 = xml_doc.CreateAttribute("OCCDATE");
                        hh1 = new string[0];


                        hh1 = tod6md[5].Split(',');
                        if (hh1[1] != "00/00/00 00:00:00")
                        {
                            attributetod1mdd2.Value = hh1[1];
                        }
                        else
                        {
                            attributetod1mdd2.Value = "00/00/00 00:00:00";
                        }

                        Temptod6md_h5.Attributes.Append(attributetod1mdd2);
                        attributeprmdtod121 = xml_doc.CreateAttribute("TOD");
                        attributeprmdtod121.Value = "6";
                        Temptod6md_h5.Attributes.Append(attributeprmdtod121);
                        attributetod1mdd21 = xml_doc.CreateAttribute("PARAMCODE");
                        attributetod1mdd21.Value = "P7-4-6-18-0";
                        Temptod6md_h5.Attributes.Append(attributetod1mdd21);
                        attributetod1mdd = xml_doc.CreateAttribute("UNIT");
                        attributetod1mdd.Value = "k";
                        Temptod6md_h5.Attributes.Append(attributetod1mdd);
                        attributetod1mdd1 = xml_doc.CreateAttribute("VALUE");
                        hh1 = new string[0];


                        hh1 = tod6md[5].Split(',');
                        if (hh1[0] != "")
                        {
                            attributetod1mdd1.Value = hh1[0];
                        }
                        else
                        {
                            attributetod1mdd1.Value = "0";
                        }

                        Temptod6md_h5.Attributes.Append(attributetod1mdd1);
                        h5rtc.AppendChild(Temptod6md_h5);
                    }
                    ///d3-06//
                    if (md.Length > 6 && md[6] != "")
                    {
                        attributert = xml_doc.CreateAttribute("DATETIME");
                        hh1 = new string[0];


                        hh1 = md[5].Split(',');
                        if (hh1[1] != "00/00/00 00:00:00")
                        {
                            attributert.Value = hh1[1];
                        }
                        else
                        {
                            attributert.Value = "00/00/00 00:00:00";
                        }
                        //  attributert.Value = md[5].Substring(h, 8) + "00:00"; ;
                        h6rtc.Attributes.Append(attributert);
                        attribute1rt = xml_doc.CreateAttribute("MECHANSIM");
                        attribute1rt.Value = "AUTO";
                        h6rtc.Attributes.Append(attribute1rt);
                        //Meter31.AppendChild(prsntrtc);
                        Meter31.AppendChild(h6rtc);
                        attributert2 = xml_doc.CreateAttribute("DATETIME");
                        hh1 = new string[0];


                        hh1 = md[6].Split(',');
                        if (hh1[1] != "00/00/00 00:00:00")
                        {
                            attributert2.Value = hh1[1];
                        }
                        else
                        {
                            attributert2.Value = "00/00/00 00:00:00";
                        }
                        //   attributert2.Value = md[6].Substring(h, 8) + "00:00"; ;
                        h6rtc2.Attributes.Append(attributert2);
                        attribute1rt2 = xml_doc.CreateAttribute("MECHANSIM");
                        attribute1rt2.Value = "AUTO";
                        h6rtc2.Attributes.Append(attribute1rt2);
                        h6rtc.AppendChild(h6rtc2);

                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P7-1-5-0-0";
                        TempkWh_H6.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "k";
                        TempkWh_H6.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        if (kwh[6].Length > 0 && kwh[6] != "")
                        {
                            attributeprkwh1.Value = kwh[6];
                        }
                        else
                        {
                            attributeprkwh1.Value = "0.00";
                        }
                        TempkWh_H6.Attributes.Append(attributeprkwh1);
                        h6rtc.AppendChild(TempkWh_H6);
                        ///tod1kwh
                        attributeprkwhtod121 = xml_doc.CreateAttribute("TOD");
                        attributeprkwhtod121.Value = "1";
                        Temptod1kwh_h6.Attributes.Append(attributeprkwhtod121);
                        attributeprkwhtod12 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwhtod12.Value = "P7-1-18-0-0";
                        Temptod1kwh_h6.Attributes.Append(attributeprkwhtod12);
                        attributeprkwhtod1 = xml_doc.CreateAttribute("UNIT");
                        attributeprkwhtod1.Value = "k";
                        Temptod1kwh_h6.Attributes.Append(attributeprkwhtod1);
                        attributeprkwhtod11 = xml_doc.CreateAttribute("VALUE");
                        if (tod1kwh[6].Length > 0 && tod1kwh[6] != "")
                        {
                            attributeprkwhtod11.Value = tod1kwh[6];
                        }
                        else
                        {
                            attributeprkwhtod11.Value = "0.00";
                        }
                        Temptod1kwh_h6.Attributes.Append(attributeprkwhtod11);
                        h6rtc.AppendChild(Temptod1kwh_h6);
                        ///tod2kwh
                        attributeprkwhtod121 = xml_doc.CreateAttribute("TOD");
                        attributeprkwhtod121.Value = "2";
                        Temptod2kwh_h6.Attributes.Append(attributeprkwhtod121);
                        attributeprkwhtod12 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwhtod12.Value = "P7-1-18-0-0";
                        Temptod2kwh_h6.Attributes.Append(attributeprkwhtod12);
                        attributeprkwhtod1 = xml_doc.CreateAttribute("UNIT");
                        attributeprkwhtod1.Value = "k";
                        Temptod2kwh_h6.Attributes.Append(attributeprkwhtod1);
                        attributeprkwhtod11 = xml_doc.CreateAttribute("VALUE");
                        if (tod2kwh[6].Length > 0 && tod2kwh[6] != "")
                        {
                            attributeprkwhtod11.Value = tod2kwh[6];
                        }
                        else
                        {
                            attributeprkwhtod11.Value = "0.00";
                        }
                        Temptod2kwh_h6.Attributes.Append(attributeprkwhtod11);
                        h6rtc.AppendChild(Temptod2kwh_h6);
                        ///tod3kwh
                        attributeprkwhtod121 = xml_doc.CreateAttribute("TOD");
                        attributeprkwhtod121.Value = "3";
                        Temptod3kwh_h6.Attributes.Append(attributeprkwhtod121);
                        attributeprkwhtod12 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwhtod12.Value = "P7-1-18-0-0";
                        Temptod3kwh_h6.Attributes.Append(attributeprkwhtod12);
                        attributeprkwhtod1 = xml_doc.CreateAttribute("UNIT");
                        attributeprkwhtod1.Value = "k";
                        Temptod3kwh_h6.Attributes.Append(attributeprkwhtod1);
                        attributeprkwhtod11 = xml_doc.CreateAttribute("VALUE");
                        if (tod3kwh[6].Length > 0 && tod3kwh[6] != "")
                        {
                            attributeprkwhtod11.Value = tod3kwh[6];
                        }
                        else
                        {
                            attributeprkwhtod11.Value = "0.00";
                        }
                        Temptod3kwh_h6.Attributes.Append(attributeprkwhtod11);
                        h6rtc.AppendChild(Temptod3kwh_h6);
                        ///tod4kwh
                        attributeprkwhtod121 = xml_doc.CreateAttribute("TOD");
                        attributeprkwhtod121.Value = "4";
                        Temptod4kwh_h6.Attributes.Append(attributeprkwhtod121);
                        attributeprkwhtod12 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwhtod12.Value = "P7-1-18-0-0";
                        Temptod4kwh_h6.Attributes.Append(attributeprkwhtod12);
                        attributeprkwhtod1 = xml_doc.CreateAttribute("UNIT");
                        attributeprkwhtod1.Value = "k";
                        Temptod4kwh_h6.Attributes.Append(attributeprkwhtod1);
                        attributeprkwhtod11 = xml_doc.CreateAttribute("VALUE");
                        if (tod4kwh[6].Length > 0 && tod4kwh[6] != "")
                        {
                            attributeprkwhtod11.Value = tod4kwh[6];
                        }
                        else
                        {
                            attributeprkwhtod11.Value = "0.00";
                        }
                        Temptod4kwh_h6.Attributes.Append(attributeprkwhtod11);
                        h6rtc.AppendChild(Temptod4kwh_h6);
                        ///tod5kwh
                        attributeprkwhtod121 = xml_doc.CreateAttribute("TOD");
                        attributeprkwhtod121.Value = "5";
                        Temptod5kwh_h6.Attributes.Append(attributeprkwhtod121);
                        attributeprkwhtod12 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwhtod12.Value = "P7-1-18-0-0";
                        Temptod5kwh_h6.Attributes.Append(attributeprkwhtod12);
                        attributeprkwhtod1 = xml_doc.CreateAttribute("UNIT");
                        attributeprkwhtod1.Value = "k";
                        Temptod5kwh_h6.Attributes.Append(attributeprkwhtod1);
                        attributeprkwhtod11 = xml_doc.CreateAttribute("VALUE");
                        if (tod5kwh[6].Length > 0 && tod5kwh[6] != "")
                        {
                            attributeprkwhtod11.Value = tod5kwh[6];
                        }
                        else
                        {
                            attributeprkwhtod11.Value = "0.00";
                        }
                        Temptod5kwh_h6.Attributes.Append(attributeprkwhtod11);
                        h6rtc.AppendChild(Temptod5kwh_h6);
                        ///tod6kwh
                        attributeprkwhtod121 = xml_doc.CreateAttribute("TOD");
                        attributeprkwhtod121.Value = "6";
                        Temptod6kwh_h6.Attributes.Append(attributeprkwhtod121);
                        attributeprkwhtod12 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwhtod12.Value = "P7-1-18-0-0";
                        Temptod6kwh_h6.Attributes.Append(attributeprkwhtod12);
                        attributeprkwhtod1 = xml_doc.CreateAttribute("UNIT");
                        attributeprkwhtod1.Value = "k";
                        Temptod6kwh_h6.Attributes.Append(attributeprkwhtod1);
                        attributeprkwhtod11 = xml_doc.CreateAttribute("VALUE");
                        if (tod6kwh[6].Length > 0 && tod6kwh[6] != "")
                        {
                            attributeprkwhtod11.Value = tod6kwh[6];
                        }
                        else
                        {
                            attributeprkwhtod11.Value = "0.00";
                        }
                        Temptod6kwh_h6.Attributes.Append(attributeprkwhtod11);
                        h6rtc.AppendChild(Temptod6kwh_h6);
                        ///h1md
                        attributeprmdd2 = xml_doc.CreateAttribute("OCCDATE");
                        hh1 = new string[0];


                        hh1 = md[6].Split(',');
                        if (hh1[1] != "00/00/00 00:00:00")
                        {
                            attributeprmdd2.Value = hh1[1];
                        }
                        else
                        {
                            attributeprmdd2.Value = "00/00/00 00:00:00";
                        }

                        Tempmd_H6.Attributes.Append(attributeprmdd2);
                        attributeprmd2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprmd2.Value = "P7-4-6-18-0";
                        Tempmd_H6.Attributes.Append(attributeprmd2);
                        attributeprmd = xml_doc.CreateAttribute("UNIT");
                        attributeprmd.Value = "k";
                        Tempmd_H6.Attributes.Append(attributeprmd);
                        attributeprmd1 = xml_doc.CreateAttribute("VALUE");
                        hh1 = new string[0];


                        hh1 = md[6].Split(',');
                        if (hh1[0] != "")
                        {
                            attributeprmd1.Value = hh1[0];
                        }
                        else
                        {
                            attributeprmd1.Value = "0";
                        }

                        Tempmd_H6.Attributes.Append(attributeprmd1);
                        h6rtc.AppendChild(Tempmd_H6);
                        //tod1md//
                        attributetod1mdd2 = xml_doc.CreateAttribute("OCCDATE");
                        hh1 = new string[0];


                        hh1 = tod1md[6].Split(',');
                        if (hh1[1] != "00/00/00 00:00:00")
                        {
                            attributetod1mdd2.Value = hh1[1];
                        }
                        else
                        {
                            attributetod1mdd2.Value = "00/00/00 00:00:00";
                        }

                        Temptod1md_h6.Attributes.Append(attributetod1mdd2);
                        attributeprmdtod121 = xml_doc.CreateAttribute("TOD");
                        attributeprmdtod121.Value = "1";
                        Temptod1md_h6.Attributes.Append(attributeprmdtod121);
                        attributetod1mdd21 = xml_doc.CreateAttribute("PARAMCODE");
                        attributetod1mdd21.Value = "P7-4-6-18-0";
                        Temptod1md_h6.Attributes.Append(attributetod1mdd21);
                        attributetod1mdd = xml_doc.CreateAttribute("UNIT");
                        attributetod1mdd.Value = "k";
                        Temptod1md_h6.Attributes.Append(attributetod1mdd);
                        attributetod1mdd1 = xml_doc.CreateAttribute("VALUE");
                        hh1 = new string[0];


                        hh1 = tod1md[6].Split(',');
                        if (hh1[0] != "")
                        {
                            attributetod1mdd1.Value = hh1[0];
                        }
                        else
                        {
                            attributetod1mdd1.Value = "0";
                        }

                        Temptod1md_h6.Attributes.Append(attributetod1mdd1);
                        h6rtc.AppendChild(Temptod1md_h6);
                        ///tod2h1//
                        attributetod1mdd2 = xml_doc.CreateAttribute("OCCDATE");
                        hh1 = new string[0];


                        hh1 = tod2md[6].Split(',');
                        if (hh1[1] != "00/00/00 00:00:00")
                        {
                            attributetod1mdd2.Value = hh1[1];
                        }
                        else
                        {
                            attributetod1mdd2.Value = "00/00/00 00:00:00";
                        }

                        Temptod2md_h6.Attributes.Append(attributetod1mdd2);
                        attributeprmdtod121 = xml_doc.CreateAttribute("TOD");
                        attributeprmdtod121.Value = "2";
                        Temptod2md_h6.Attributes.Append(attributeprmdtod121);
                        attributetod1mdd21 = xml_doc.CreateAttribute("PARAMCODE");
                        attributetod1mdd21.Value = "P7-4-6-18-0";
                        Temptod2md_h6.Attributes.Append(attributetod1mdd21);
                        attributetod1mdd = xml_doc.CreateAttribute("UNIT");
                        attributetod1mdd.Value = "k";
                        Temptod2md_h6.Attributes.Append(attributetod1mdd);
                        attributetod1mdd1 = xml_doc.CreateAttribute("VALUE");
                        hh1 = new string[0];


                        hh1 = tod2md[6].Split(',');
                        if (hh1[0] != "")
                        {
                            attributetod1mdd1.Value = hh1[0];
                        }
                        else
                        {
                            attributetod1mdd1.Value = "0";
                        }

                        Temptod2md_h6.Attributes.Append(attributetod1mdd1);
                        h6rtc.AppendChild(Temptod2md_h6);
                        //tod3md//
                        attributetod1mdd2 = xml_doc.CreateAttribute("OCCDATE");
                        hh1 = new string[0];


                        hh1 = tod3md[6].Split(',');

                        if (hh1[1] != "00/00/00 00:00:00")
                        {
                            attributetod1mdd2.Value = hh1[1];
                        }
                        else
                        {
                            attributetod1mdd2.Value = "00/00/00 00:00:00";
                        }

                        Temptod3md_h6.Attributes.Append(attributetod1mdd2);
                        attributeprmdtod121 = xml_doc.CreateAttribute("TOD");
                        attributeprmdtod121.Value = "3";
                        Temptod3md_h6.Attributes.Append(attributeprmdtod121);
                        attributetod1mdd21 = xml_doc.CreateAttribute("PARAMCODE");
                        attributetod1mdd21.Value = "P7-4-6-18-0";
                        Temptod3md_h6.Attributes.Append(attributetod1mdd21);
                        attributetod1mdd = xml_doc.CreateAttribute("UNIT");
                        attributetod1mdd.Value = "k";
                        Temptod3md_h6.Attributes.Append(attributetod1mdd);
                        attributetod1mdd1 = xml_doc.CreateAttribute("VALUE");
                        hh1 = new string[0];


                        hh1 = tod3md[6].Split(',');
                        if (hh1[0] != "")
                        {
                            attributetod1mdd1.Value = hh1[0];
                        }
                        else
                        {
                            attributetod1mdd1.Value = "0";
                        }

                        Temptod3md_h6.Attributes.Append(attributetod1mdd1);
                        h6rtc.AppendChild(Temptod3md_h6);
                        ///tod4h1//
                        attributetod1mdd2 = xml_doc.CreateAttribute("OCCDATE");
                        hh1 = new string[0];


                        hh1 = tod4md[6].Split(',');
                        if (hh1[1] != "00/00/00 00:00:00")
                        {
                            attributetod1mdd2.Value = hh1[1];
                        }
                        else
                        {
                            attributetod1mdd2.Value = "00/00/00 00:00:00";
                        }

                        Temptod4md_h6.Attributes.Append(attributetod1mdd2);
                        attributeprmdtod121 = xml_doc.CreateAttribute("TOD");
                        attributeprmdtod121.Value = "2";
                        Temptod4md_h6.Attributes.Append(attributeprmdtod121);
                        attributetod1mdd21 = xml_doc.CreateAttribute("PARAMCODE");
                        attributetod1mdd21.Value = "P7-4-6-18-0";
                        Temptod4md_h6.Attributes.Append(attributetod1mdd21);
                        attributetod1mdd = xml_doc.CreateAttribute("UNIT");
                        attributetod1mdd.Value = "k";
                        Temptod4md_h6.Attributes.Append(attributetod1mdd);
                        attributetod1mdd1 = xml_doc.CreateAttribute("VALUE");
                        hh1 = new string[0];


                        hh1 = tod4md[6].Split(',');
                        if (hh1[0] != "")
                        {
                            attributetod1mdd1.Value = hh1[0];
                        }
                        else
                        {
                            attributetod1mdd1.Value = "0";
                        }

                        Temptod4md_h6.Attributes.Append(attributetod1mdd1);
                        h6rtc.AppendChild(Temptod4md_h6);
                        //tod5md//
                        attributetod1mdd2 = xml_doc.CreateAttribute("OCCDATE");
                        hh1 = new string[0];


                        hh1 = tod5md[6].Split(',');
                        if (hh1[1] != "00/00/00 00:00:00")
                        {
                            attributetod1mdd2.Value = hh1[1];
                        }
                        else
                        {
                            attributetod1mdd2.Value = "00/00/00 00:00:00";
                        }

                        Temptod5md_h6.Attributes.Append(attributetod1mdd2);
                        attributeprmdtod121 = xml_doc.CreateAttribute("TOD");
                        attributeprmdtod121.Value = "5";
                        Temptod5md_h6.Attributes.Append(attributeprmdtod121);
                        attributetod1mdd21 = xml_doc.CreateAttribute("PARAMCODE");
                        attributetod1mdd21.Value = "P7-4-6-18-0";
                        Temptod5md_h6.Attributes.Append(attributetod1mdd21);
                        attributetod1mdd = xml_doc.CreateAttribute("UNIT");
                        attributetod1mdd.Value = "k";
                        Temptod5md_h6.Attributes.Append(attributetod1mdd);
                        attributetod1mdd1 = xml_doc.CreateAttribute("VALUE");
                        hh1 = new string[0];


                        hh1 = tod5md[6].Split(',');
                        if (hh1[0] != "")
                        {
                            attributetod1mdd1.Value = hh1[0];
                        }
                        else
                        {
                            attributetod1mdd1.Value = "0";
                        }

                        Temptod5md_h6.Attributes.Append(attributetod1mdd1);
                        h6rtc.AppendChild(Temptod5md_h6);
                        ///tod6h1//
                        attributetod1mdd2 = xml_doc.CreateAttribute("OCCDATE");
                        hh1 = new string[0];


                        hh1 = tod6md[6].Split(',');
                        if (hh1[1] != "00/00/00 00:00:00")
                        {
                            attributetod1mdd2.Value = hh1[1];
                        }
                        else
                        {
                            attributetod1mdd2.Value = "00/00/00 00:00:00";
                        }

                        Temptod6md_h6.Attributes.Append(attributetod1mdd2);
                        attributeprmdtod121 = xml_doc.CreateAttribute("TOD");
                        attributeprmdtod121.Value = "6";
                        Temptod6md_h6.Attributes.Append(attributeprmdtod121);
                        attributetod1mdd21 = xml_doc.CreateAttribute("PARAMCODE");
                        attributetod1mdd21.Value = "P7-4-6-18-0";
                        Temptod6md_h6.Attributes.Append(attributetod1mdd21);
                        attributetod1mdd = xml_doc.CreateAttribute("UNIT");
                        attributetod1mdd.Value = "k";
                        Temptod6md_h6.Attributes.Append(attributetod1mdd);
                        attributetod1mdd1 = xml_doc.CreateAttribute("VALUE");
                        hh1 = new string[0];


                        hh1 = tod6md[6].Split(',');
                        if (hh1[0] != "")
                        {
                            attributetod1mdd1.Value = hh1[0];
                        }
                        else
                        {
                            attributetod1mdd1.Value = "0";
                        }

                        Temptod6md_h6.Attributes.Append(attributetod1mdd1);
                        h6rtc.AppendChild(Temptod6md_h6);
                    }
                }
                ///tamp/////
                int idd = j + 1;
                string SQL = "SELECT [Event Type],[Event_Status],[Meter RTC],[Kwh],[Voltage],[Active ccurrent],[Event_Code],[Index],[VOLTAGE(Vr)],[CURRENT(Ir)] FROM Temper_statusSort WHERE Index = " + idd + "";
                OleDbDataAdapter da = new OleDbDataAdapter(SQL, c);
                DataTable dt = new DataTable();
                da.Fill(dt);
                int rowcnt = 0;
                while (rowcnt < dt.Rows.Count)
                {
                    //if (tampind.Length != 0)
                    //{
                    //    if (ind == 0)
                    //    {
                    //        ind = 0;
                    //    }
                    //    else
                    //    {
                    //        ind = ind;
                    //    }
                    // int index = Array.IndexOf(tampind, j+1);
                    // while (int.Parse(tampind[ind]) == j + 1)
                    //     while (Array.IndexOf(tampind, j + 1)!=-1)
                    //  {
                    if (dt.Rows[rowcnt][0].ToString() == "Neutral missing" && dt.Rows[rowcnt][1].ToString() == "Occurrence")
                    {
                        attributert = xml_doc.CreateAttribute("CODE");
                        attributert.Value = dt.Rows[rowcnt][6].ToString();
                        tamprtcneuoc.Attributes.Append(attributert);
                        attributeprkwh1 = xml_doc.CreateAttribute("STATUS");
                        attributeprkwh1.Value = "0";
                        tamprtcneuoc.Attributes.Append(attributeprkwh1);
                        attribute1rt = xml_doc.CreateAttribute("TIME");
                        attribute1rt.Value = dt.Rows[rowcnt][2].ToString();
                        tamprtcneuoc.Attributes.Append(attribute1rt);
                        tampevent.AppendChild(tamprtcneuoc);

                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P1-2-1-1-0";
                        Tampsanpvolneuoc.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "V";
                        Tampsanpvolneuoc.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = dt.Rows[rowcnt][4].ToString();
                        Tampsanpvolneuoc.Attributes.Append(attributeprkwh1);
                        tamprtcneuoc.AppendChild(Tampsanpvolneuoc);
                        ///rr//
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P1-2-2-1-0";
                        TampsanpvolneuocR.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "V";
                        TampsanpvolneuocR.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = dt.Rows[rowcnt][8].ToString();
                        TampsanpvolneuocR.Attributes.Append(attributeprkwh1);
                        tamprtcneuoc.AppendChild(TampsanpvolneuocR);
                        ///
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P2-2-1-1-0";
                        Tampsanpcurrneuoc.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "A";
                        Tampsanpcurrneuoc.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = dt.Rows[rowcnt][5].ToString();
                        Tampsanpcurrneuoc.Attributes.Append(attributeprkwh1);
                        tamprtcneuoc.AppendChild(Tampsanpcurrneuoc);
                        ///r
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P2-2-2-1-0";
                        TampsanpcurrneuocR.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "A";
                        TampsanpcurrneuocR.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = dt.Rows[rowcnt][9].ToString();
                        TampsanpcurrneuocR.Attributes.Append(attributeprkwh1);
                        tamprtcneuoc.AppendChild(TampsanpcurrneuocR);

                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P7-1-18-0-0";
                        Tampsanpkwhneuoc.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "k";
                        Tampsanpkwhneuoc.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = dt.Rows[rowcnt][3].ToString();
                        Tampsanpkwhneuoc.Attributes.Append(attributeprkwh1);
                        tamprtcneuoc.AppendChild(Tampsanpkwhneuoc);
                    }
                    if (dt.Rows[rowcnt][0].ToString() == "Neutral missing" && dt.Rows[rowcnt][1].ToString() == "Restoration")
                    {
                        attributert = xml_doc.CreateAttribute("CODE");
                        attributert.Value = dt.Rows[rowcnt][6].ToString();
                        tamprtcneure.Attributes.Append(attributert);
                        attributeprkwh1 = xml_doc.CreateAttribute("STATUS");
                        attributeprkwh1.Value = "1";
                        tamprtcneure.Attributes.Append(attributeprkwh1);
                        attribute1rt = xml_doc.CreateAttribute("TIME");
                        attribute1rt.Value = dt.Rows[rowcnt][2].ToString();
                        tamprtcneure.Attributes.Append(attribute1rt);
                        tampevent.AppendChild(tamprtcneure);

                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P1-2-1-1-0";
                        Tampsanpvolneure.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "V";
                        Tampsanpvolneure.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = dt.Rows[rowcnt][4].ToString();
                        Tampsanpvolneure.Attributes.Append(attributeprkwh1);
                        tamprtcneure.AppendChild(Tampsanpvolneure);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P1-2-2-1-0";
                        TampsanpvolneureR.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "Vr";
                        TampsanpvolneureR.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = dt.Rows[rowcnt][8].ToString();
                        TampsanpvolneureR.Attributes.Append(attributeprkwh1);
                        tamprtcneure.AppendChild(TampsanpvolneureR);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P2-2-1-1-0";
                        Tampsanpcurrneure.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "A";
                        Tampsanpcurrneure.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = dt.Rows[rowcnt][5].ToString();
                        Tampsanpcurrneure.Attributes.Append(attributeprkwh1);
                        tamprtcneure.AppendChild(Tampsanpcurrneure);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P2-2-2-1-0";
                        TampsanpcurrneureR.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "A";
                        TampsanpcurrneureR.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = dt.Rows[rowcnt][9].ToString();
                        TampsanpcurrneureR.Attributes.Append(attributeprkwh1);
                        tamprtcneure.AppendChild(TampsanpcurrneureR);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P7-1-18-0-0";
                        Tampsanpkwhneure.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "k";
                        Tampsanpkwhneure.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = dt.Rows[rowcnt][3].ToString();
                        Tampsanpkwhneure.Attributes.Append(attributeprkwh1);
                        tamprtcneure.AppendChild(Tampsanpkwhneure);
                    }
                    if (dt.Rows[rowcnt][0].ToString() == "B-Phase-VT Link missing" && dt.Rows[rowcnt][1].ToString() == "Occurrence")
                    {
                        attributert = xml_doc.CreateAttribute("CODE");
                        attributert.Value = dt.Rows[rowcnt][6].ToString();
                        tamprtcBVTLINKoc.Attributes.Append(attributert);
                        attributeprkwh1 = xml_doc.CreateAttribute("STATUS");
                        attributeprkwh1.Value = "0";
                        tamprtcBVTLINKoc.Attributes.Append(attributeprkwh1);
                        attribute1rt = xml_doc.CreateAttribute("TIME");
                        attribute1rt.Value = dt.Rows[rowcnt][2].ToString();
                        tamprtcBVTLINKoc.Attributes.Append(attribute1rt);
                        tampevent.AppendChild(tamprtcBVTLINKoc);

                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P1-2-1-1-0";
                        TampsanpvolBVTLINKoc.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "V";
                        TampsanpvolBVTLINKoc.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = dt.Rows[rowcnt][4].ToString();
                        TampsanpvolBVTLINKoc.Attributes.Append(attributeprkwh1);
                        tamprtcBVTLINKoc.AppendChild(TampsanpvolBVTLINKoc);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P1-2-2-1-0";
                        TampsanpvolBVTLINKocR.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "Vr";
                        TampsanpvolBVTLINKocR.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = dt.Rows[rowcnt][8].ToString();
                        TampsanpvolBVTLINKocR.Attributes.Append(attributeprkwh1);
                        tamprtcBVTLINKoc.AppendChild(TampsanpvolBVTLINKocR);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P2-2-1-1-0";
                        TampsanpcurrBVTLINKoc.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "A";
                        TampsanpcurrBVTLINKoc.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = dt.Rows[rowcnt][5].ToString();
                        TampsanpcurrBVTLINKoc.Attributes.Append(attributeprkwh1);
                        tamprtcBVTLINKoc.AppendChild(TampsanpcurrBVTLINKoc);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P2-2-2-1-0";
                        TampsanpcurrBVTLINKocR.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "A";
                        TampsanpcurrBVTLINKocR.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = dt.Rows[rowcnt][9].ToString();
                        TampsanpcurrBVTLINKocR.Attributes.Append(attributeprkwh1);
                        tamprtcBVTLINKoc.AppendChild(TampsanpcurrBVTLINKocR);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P7-1-18-0-0";
                        TampsanpkwhBVTLINKoc.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "k";
                        TampsanpkwhBVTLINKoc.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = dt.Rows[rowcnt][3].ToString();
                        TampsanpkwhBVTLINKoc.Attributes.Append(attributeprkwh1);
                        tamprtcBVTLINKoc.AppendChild(TampsanpkwhBVTLINKoc);
                    }
                    if (dt.Rows[rowcnt][0].ToString() == "B-Phase-VT Link missing" && dt.Rows[rowcnt][1].ToString() == "Restoration")
                    {
                        attributert = xml_doc.CreateAttribute("CODE");
                        attributert.Value = dt.Rows[rowcnt][6].ToString();
                        tamprtcBVTLINKre.Attributes.Append(attributert);
                        attributeprkwh1 = xml_doc.CreateAttribute("STATUS");
                        attributeprkwh1.Value = "1";
                        tamprtcBVTLINKre.Attributes.Append(attributeprkwh1);
                        attribute1rt = xml_doc.CreateAttribute("TIME");
                        attribute1rt.Value = dt.Rows[rowcnt][2].ToString();
                        tamprtcBVTLINKre.Attributes.Append(attribute1rt);
                        tampevent.AppendChild(tamprtcBVTLINKre);

                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P1-2-1-1-0";
                        TampsanpvolBVTLINKre.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "V";
                        TampsanpvolBVTLINKre.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = dt.Rows[rowcnt][4].ToString();
                        TampsanpvolBVTLINKre.Attributes.Append(attributeprkwh1);
                        tamprtcBVTLINKre.AppendChild(TampsanpvolBVTLINKre);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P1-2-2-1-0";
                        TampsanpvolBVTLINKreR.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "Vr";
                        TampsanpvolBVTLINKreR.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = dt.Rows[rowcnt][8].ToString();
                        TampsanpvolBVTLINKreR.Attributes.Append(attributeprkwh1);
                        tamprtcBVTLINKre.AppendChild(TampsanpvolBVTLINKreR);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P2-2-1-1-0";
                        TampsanpcurrBVTLINKre.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "A";
                        TampsanpcurrBVTLINKre.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = dt.Rows[rowcnt][5].ToString();
                        TampsanpcurrBVTLINKre.Attributes.Append(attributeprkwh1);
                        tamprtcBVTLINKre.AppendChild(TampsanpcurrBVTLINKre);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P2-2-2-1-0";
                        TampsanpcurrBVTLINKreR.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "A";
                        TampsanpcurrBVTLINKreR.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = dt.Rows[rowcnt][9].ToString();
                        TampsanpcurrBVTLINKreR.Attributes.Append(attributeprkwh1);
                        tamprtcBVTLINKre.AppendChild(TampsanpcurrBVTLINKreR);
                        ///
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P7-1-18-0-0";
                        TampsanpkwhBVTLINKre.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "k";
                        TampsanpkwhBVTLINKre.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = dt.Rows[rowcnt][3].ToString();
                        TampsanpkwhBVTLINKre.Attributes.Append(attributeprkwh1);
                        tamprtcBVTLINKre.AppendChild(TampsanpkwhBVTLINKre);
                    }
                    if (dt.Rows[rowcnt][0].ToString() == "Y-Phase-VT Link missing" && dt.Rows[rowcnt][1].ToString() == "Occurrence")
                    {
                        attributert = xml_doc.CreateAttribute("CODE");
                        attributert.Value = dt.Rows[rowcnt][6].ToString();
                        tamprtcYVTLINKoc.Attributes.Append(attributert);
                        attributeprkwh1 = xml_doc.CreateAttribute("STATUS");
                        attributeprkwh1.Value = "0";
                        tamprtcYVTLINKoc.Attributes.Append(attributeprkwh1);
                        attribute1rt = xml_doc.CreateAttribute("TIME");
                        attribute1rt.Value = dt.Rows[rowcnt][2].ToString();
                        tamprtcYVTLINKoc.Attributes.Append(attribute1rt);
                        tampevent.AppendChild(tamprtcYVTLINKoc);

                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P1-2-1-1-0";
                        TampsanpvolYVTLINKoc.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "V";
                        TampsanpvolYVTLINKoc.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = dt.Rows[rowcnt][4].ToString();
                        TampsanpvolYVTLINKoc.Attributes.Append(attributeprkwh1);
                        tamprtcYVTLINKoc.AppendChild(TampsanpvolYVTLINKoc);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P1-2-2-1-0";
                        TampsanpvolYVTLINKocR.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "Vr";
                        TampsanpvolYVTLINKocR.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = dt.Rows[rowcnt][8].ToString();
                        TampsanpvolYVTLINKocR.Attributes.Append(attributeprkwh1);
                        tamprtcYVTLINKoc.AppendChild(TampsanpvolYVTLINKocR);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P2-2-1-1-0";
                        TampsanpcurrYVTLINKoc.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "A";
                        TampsanpcurrYVTLINKoc.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = dt.Rows[rowcnt][5].ToString();
                        TampsanpcurrYVTLINKoc.Attributes.Append(attributeprkwh1);
                        tamprtcYVTLINKoc.AppendChild(TampsanpcurrYVTLINKoc);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P2-2-2-1-0";
                        TampsanpcurrYVTLINKocR.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "A";
                        TampsanpcurrYVTLINKocR.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = dt.Rows[rowcnt][9].ToString();
                        TampsanpcurrYVTLINKocR.Attributes.Append(attributeprkwh1);
                        tamprtcYVTLINKoc.AppendChild(TampsanpcurrYVTLINKocR);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P7-1-18-0-0";
                        TampsanpkwhYVTLINKoc.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "k";
                        TampsanpkwhYVTLINKoc.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = dt.Rows[rowcnt][3].ToString();
                        TampsanpkwhYVTLINKoc.Attributes.Append(attributeprkwh1);
                        tamprtcYVTLINKoc.AppendChild(TampsanpkwhYVTLINKoc);
                    }
                    if (dt.Rows[rowcnt][0].ToString() == "Y-Phase-VT Link missing" && dt.Rows[rowcnt][1].ToString() == "Restoration")
                    {
                        attributert = xml_doc.CreateAttribute("CODE");
                        attributert.Value = dt.Rows[rowcnt][6].ToString();
                        tamprtcYVTLINKre.Attributes.Append(attributert);
                        attributeprkwh1 = xml_doc.CreateAttribute("STATUS");
                        attributeprkwh1.Value = "1";
                        tamprtcYVTLINKre.Attributes.Append(attributeprkwh1);
                        attribute1rt = xml_doc.CreateAttribute("TIME");
                        attribute1rt.Value = dt.Rows[rowcnt][2].ToString();
                        tamprtcYVTLINKre.Attributes.Append(attribute1rt);
                        tampevent.AppendChild(tamprtcYVTLINKre);

                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P1-2-1-1-0";
                        TampsanpvolYVTLINKre.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "V";
                        TampsanpvolYVTLINKre.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = dt.Rows[rowcnt][4].ToString();
                        TampsanpvolYVTLINKre.Attributes.Append(attributeprkwh1);
                        tamprtcYVTLINKre.AppendChild(TampsanpvolYVTLINKre);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P1-2-2-1-0";
                        TampsanpvolYVTLINKreR.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "Vr";
                        TampsanpvolYVTLINKreR.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = dt.Rows[rowcnt][8].ToString();
                        TampsanpvolYVTLINKreR.Attributes.Append(attributeprkwh1);
                        tamprtcYVTLINKre.AppendChild(TampsanpvolYVTLINKreR);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P2-2-1-1-0";
                        TampsanpcurrYVTLINKre.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "A";
                        TampsanpcurrYVTLINKre.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = dt.Rows[rowcnt][5].ToString();
                        TampsanpcurrYVTLINKre.Attributes.Append(attributeprkwh1);
                        tamprtcYVTLINKre.AppendChild(TampsanpcurrYVTLINKre);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P2-2-2-1-0";
                        TampsanpcurrYVTLINKreR.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "A";
                        TampsanpcurrYVTLINKreR.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = dt.Rows[rowcnt][9].ToString();
                        TampsanpcurrYVTLINKreR.Attributes.Append(attributeprkwh1);
                        tamprtcYVTLINKre.AppendChild(TampsanpcurrYVTLINKreR);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P7-1-18-0-0";
                        TampsanpkwhYVTLINKre.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "k";
                        TampsanpkwhYVTLINKre.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = dt.Rows[rowcnt][3].ToString();
                        TampsanpkwhYVTLINKre.Attributes.Append(attributeprkwh1);
                        tamprtcYVTLINKre.AppendChild(TampsanpkwhYVTLINKre);
                    }
                    if (dt.Rows[rowcnt][0].ToString() == "R-Phase-VT Link missing" && dt.Rows[rowcnt][1].ToString() == "Occurrence")
                    {
                        attributert = xml_doc.CreateAttribute("CODE");
                        attributert.Value = dt.Rows[rowcnt][6].ToString();
                        tamprtcRVTLINKoc.Attributes.Append(attributert);
                        attributeprkwh1 = xml_doc.CreateAttribute("STATUS");
                        attributeprkwh1.Value = "0";
                        tamprtcRVTLINKoc.Attributes.Append(attributeprkwh1);
                        attribute1rt = xml_doc.CreateAttribute("TIME");
                        attribute1rt.Value = dt.Rows[rowcnt][2].ToString();
                        tamprtcRVTLINKoc.Attributes.Append(attribute1rt);
                        tampevent.AppendChild(tamprtcRVTLINKoc);

                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P1-2-1-1-0";
                        TampsanpvolRVTLINKoc.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "V";
                        TampsanpvolRVTLINKoc.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = dt.Rows[rowcnt][4].ToString();
                        TampsanpvolRVTLINKoc.Attributes.Append(attributeprkwh1);
                        tamprtcRVTLINKoc.AppendChild(TampsanpvolRVTLINKoc);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P1-2-2-1-0";
                        TampsanpvolRVTLINKocR.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "Vr";
                        TampsanpvolRVTLINKocR.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = dt.Rows[rowcnt][8].ToString();
                        TampsanpvolRVTLINKocR.Attributes.Append(attributeprkwh1);
                        tamprtcRVTLINKoc.AppendChild(TampsanpvolRVTLINKocR);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P2-2-1-1-0";
                        TampsanpcurrRVTLINKoc.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "A";
                        TampsanpcurrRVTLINKoc.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = dt.Rows[rowcnt][5].ToString();
                        TampsanpcurrRVTLINKoc.Attributes.Append(attributeprkwh1);
                        tamprtcRVTLINKoc.AppendChild(TampsanpcurrRVTLINKoc);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P2-2-2-1-0";
                        TampsanpcurrRVTLINKocR.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "A";
                        TampsanpcurrRVTLINKocR.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = dt.Rows[rowcnt][9].ToString();
                        TampsanpcurrRVTLINKocR.Attributes.Append(attributeprkwh1);
                        tamprtcRVTLINKoc.AppendChild(TampsanpcurrRVTLINKocR);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P7-1-18-0-0";
                        TampsanpkwhRVTLINKoc.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "k";
                        TampsanpkwhRVTLINKoc.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = dt.Rows[rowcnt][3].ToString();
                        TampsanpkwhRVTLINKoc.Attributes.Append(attributeprkwh1);
                        tamprtcRVTLINKoc.AppendChild(TampsanpkwhRVTLINKoc);
                    }
                    if (dt.Rows[rowcnt][0].ToString() == "R-Phase-VT Link missing" && dt.Rows[rowcnt][1].ToString() == "Restoration")
                    {
                        attributert = xml_doc.CreateAttribute("CODE");
                        attributert.Value = dt.Rows[rowcnt][6].ToString();
                        tamprtcRVTLINKre.Attributes.Append(attributert);
                        attributeprkwh1 = xml_doc.CreateAttribute("STATUS");
                        attributeprkwh1.Value = "1";
                        tamprtcRVTLINKre.Attributes.Append(attributeprkwh1);
                        attribute1rt = xml_doc.CreateAttribute("TIME");
                        attribute1rt.Value = dt.Rows[rowcnt][2].ToString();
                        tamprtcRVTLINKre.Attributes.Append(attribute1rt);
                        tampevent.AppendChild(tamprtcRVTLINKre);

                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P1-2-1-1-0";
                        TampsanpvolRVTLINKre.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "V";
                        TampsanpvolRVTLINKre.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = dt.Rows[rowcnt][4].ToString();
                        TampsanpvolRVTLINKre.Attributes.Append(attributeprkwh1);
                        tamprtcRVTLINKre.AppendChild(TampsanpvolRVTLINKre);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P1-2-2-1-0";
                        TampsanpvolRVTLINKreR.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "Vr";
                        TampsanpvolRVTLINKreR.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = dt.Rows[rowcnt][8].ToString();
                        TampsanpvolRVTLINKreR.Attributes.Append(attributeprkwh1);
                        tamprtcRVTLINKre.AppendChild(TampsanpvolRVTLINKreR);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P2-2-1-1-0";
                        TampsanpcurrRVTLINKre.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "A";
                        TampsanpcurrRVTLINKre.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = dt.Rows[rowcnt][5].ToString();
                        TampsanpcurrRVTLINKre.Attributes.Append(attributeprkwh1);
                        tamprtcRVTLINKre.AppendChild(TampsanpcurrRVTLINKre);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P2-2-2-1-0";
                        TampsanpcurrRVTLINKreR.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "A";
                        TampsanpcurrRVTLINKreR.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = dt.Rows[rowcnt][9].ToString();
                        TampsanpcurrRVTLINKreR.Attributes.Append(attributeprkwh1);
                        tamprtcRVTLINKre.AppendChild(TampsanpcurrRVTLINKreR);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P7-1-18-0-0";
                        TampsanpkwhRVTLINKre.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "k";
                        TampsanpkwhRVTLINKre.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = dt.Rows[rowcnt][3].ToString();
                        TampsanpkwhRVTLINKre.Attributes.Append(attributeprkwh1);
                        tamprtcRVTLINKre.AppendChild(TampsanpkwhRVTLINKre);
                    }
                    if (dt.Rows[rowcnt][0].ToString() == "Earth" && dt.Rows[rowcnt][1].ToString() == "Occurrence")
                    {
                        attributert = xml_doc.CreateAttribute("CODE");
                        attributert.Value = dt.Rows[rowcnt][6].ToString();
                        tamprtcearthoc.Attributes.Append(attributert);
                        attributeprkwh1 = xml_doc.CreateAttribute("STATUS");
                        attributeprkwh1.Value = "0";
                        tamprtcearthoc.Attributes.Append(attributeprkwh1);
                        attribute1rt = xml_doc.CreateAttribute("TIME");
                        attribute1rt.Value = dt.Rows[rowcnt][2].ToString();
                        tamprtcearthoc.Attributes.Append(attribute1rt);
                        tampevent.AppendChild(tamprtcearthoc);

                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P1-2-1-1-0";
                        Tampsanpvolearthoc.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "V";
                        Tampsanpvolearthoc.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = dt.Rows[rowcnt][4].ToString();
                        Tampsanpvolearthoc.Attributes.Append(attributeprkwh1);
                        tamprtcearthoc.AppendChild(Tampsanpvolearthoc);

                        //r///
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P1-2-2-1-0";
                        TampsanpvolearthocR.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "Vr";
                        TampsanpvolearthocR.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = dt.Rows[rowcnt][8].ToString();
                        TampsanpvolearthocR.Attributes.Append(attributeprkwh1);
                        tamprtcearthoc.AppendChild(TampsanpvolearthocR);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P2-2-1-1-0";
                        Tampsanpcurrearthoc.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "A";
                        Tampsanpcurrearthoc.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = dt.Rows[rowcnt][5].ToString();
                        Tampsanpcurrearthoc.Attributes.Append(attributeprkwh1);
                        tamprtcearthoc.AppendChild(Tampsanpcurrearthoc);
                        //r//
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P2-2-2-1-0";
                        TampsanpcurrearthocR.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "A";
                        TampsanpcurrearthocR.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = dt.Rows[rowcnt][9].ToString();
                        TampsanpcurrearthocR.Attributes.Append(attributeprkwh1);
                        tamprtcearthoc.AppendChild(TampsanpcurrearthocR);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P7-1-18-0-0";
                        Tampsanpkwhearthoc.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "k";
                        Tampsanpkwhearthoc.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = dt.Rows[rowcnt][3].ToString();
                        Tampsanpkwhearthoc.Attributes.Append(attributeprkwh1);
                        tamprtcearthoc.AppendChild(Tampsanpkwhearthoc);
                    }
                    if (dt.Rows[rowcnt][0].ToString() == "Earth" && dt.Rows[rowcnt][1].ToString() == "Restoration")
                    {
                        attributert = xml_doc.CreateAttribute("CODE");
                        attributert.Value = dt.Rows[rowcnt][6].ToString();
                        tamprtcearthre.Attributes.Append(attributert);
                        attributeprkwh1 = xml_doc.CreateAttribute("STATUS");
                        attributeprkwh1.Value = "1";
                        tamprtcearthre.Attributes.Append(attributeprkwh1);
                        attribute1rt = xml_doc.CreateAttribute("TIME");
                        attribute1rt.Value = dt.Rows[rowcnt][2].ToString();
                        tamprtcearthre.Attributes.Append(attribute1rt);
                        tampevent.AppendChild(tamprtcearthre);

                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P1-2-1-1-0";
                        Tampsanpvolearthre.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "V";
                        Tampsanpvolearthre.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = dt.Rows[rowcnt][4].ToString();
                        Tampsanpvolearthre.Attributes.Append(attributeprkwh1);
                        tamprtcearthre.AppendChild(Tampsanpvolearthre);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P1-2-2-1-0";
                        TampsanpvolearthreR.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "Vr";
                        TampsanpvolearthreR.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = dt.Rows[rowcnt][8].ToString();
                        TampsanpvolearthreR.Attributes.Append(attributeprkwh1);
                        tamprtcearthre.AppendChild(TampsanpvolearthreR);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P2-2-1-1-0";
                        Tampsanpcurrearthre.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "A";
                        Tampsanpcurrearthre.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = dt.Rows[rowcnt][5].ToString();
                        Tampsanpcurrearthre.Attributes.Append(attributeprkwh1);
                        tamprtcearthre.AppendChild(Tampsanpcurrearthre);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P2-2-2-1-0";
                        TampsanpcurrearthreR.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "A";
                        TampsanpcurrearthreR.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = dt.Rows[rowcnt][9].ToString();
                        TampsanpcurrearthreR.Attributes.Append(attributeprkwh1);
                        tamprtcearthre.AppendChild(TampsanpcurrearthreR);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P7-1-18-0-0";
                        Tampsanpkwhearthre.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "k";
                        Tampsanpkwhearthre.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = dt.Rows[rowcnt][3].ToString();
                        Tampsanpkwhearthre.Attributes.Append(attributeprkwh1);
                        tamprtcearthre.AppendChild(Tampsanpkwhearthre);
                    }
                    if (dt.Rows[rowcnt][0].ToString() == "Magnet" && dt.Rows[rowcnt][1].ToString() == "Occurrence")
                    {
                        attributert = xml_doc.CreateAttribute("CODE");
                        attributert.Value = dt.Rows[rowcnt][6].ToString();
                        tamprtcmagoc.Attributes.Append(attributert);
                        attributeprkwh1 = xml_doc.CreateAttribute("STATUS");
                        attributeprkwh1.Value = "0";
                        tamprtcmagoc.Attributes.Append(attributeprkwh1);
                        attribute1rt = xml_doc.CreateAttribute("TIME");
                        attribute1rt.Value = dt.Rows[rowcnt][2].ToString();
                        tamprtcmagoc.Attributes.Append(attribute1rt);
                        tampevent.AppendChild(tamprtcmagoc);

                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P1-2-1-1-0";
                        Tampsanpvolmagoc.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "V";
                        Tampsanpvolmagoc.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = dt.Rows[rowcnt][4].ToString();
                        Tampsanpvolmagoc.Attributes.Append(attributeprkwh1);
                        tamprtcmagoc.AppendChild(Tampsanpvolmagoc);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P1-2-2-1-0";
                        TampsanpvolmagocR.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "Vr";
                        TampsanpvolmagocR.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = dt.Rows[rowcnt][8].ToString();
                        TampsanpvolmagocR.Attributes.Append(attributeprkwh1);
                        tamprtcmagoc.AppendChild(TampsanpvolmagocR);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P2-2-1-1-0";
                        Tampsanpcurrmagoc.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "A";
                        Tampsanpcurrmagoc.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = dt.Rows[rowcnt][5].ToString();
                        Tampsanpcurrmagoc.Attributes.Append(attributeprkwh1);
                        tamprtcmagoc.AppendChild(Tampsanpcurrmagoc);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P2-2-2-1-0";
                        TampsanpcurrmagocR.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "A";
                        TampsanpcurrmagocR.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = dt.Rows[rowcnt][9].ToString();
                        TampsanpcurrmagocR.Attributes.Append(attributeprkwh1);
                        tamprtcmagoc.AppendChild(TampsanpcurrmagocR);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P7-1-18-0-0";
                        Tampsanpkwhmagoc.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "k";
                        Tampsanpkwhmagoc.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = dt.Rows[rowcnt][3].ToString();
                        Tampsanpkwhmagoc.Attributes.Append(attributeprkwh1);
                        tamprtcmagoc.AppendChild(Tampsanpkwhmagoc);
                    }
                    if (dt.Rows[rowcnt][0].ToString() == "Magnet" && dt.Rows[rowcnt][1].ToString() == "Restoration")
                    {
                        attributert = xml_doc.CreateAttribute("CODE");
                        attributert.Value = dt.Rows[rowcnt][6].ToString();
                        tamprtcmagre.Attributes.Append(attributert);
                        attributeprkwh1 = xml_doc.CreateAttribute("STATUS");
                        attributeprkwh1.Value = "1";
                        tamprtcmagre.Attributes.Append(attributeprkwh1);
                        attribute1rt = xml_doc.CreateAttribute("TIME");
                        attribute1rt.Value = dt.Rows[rowcnt][2].ToString();
                        tamprtcmagre.Attributes.Append(attribute1rt);
                        tampevent.AppendChild(tamprtcmagre);

                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P1-2-1-1-0";
                        Tampsanpvolmagre.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "V";
                        Tampsanpvolmagre.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = dt.Rows[rowcnt][4].ToString();
                        Tampsanpvolmagre.Attributes.Append(attributeprkwh1);
                        tamprtcmagre.AppendChild(Tampsanpvolmagre);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P1-2-2-1-0";
                        TampsanpvolmagreR.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "Vr";
                        TampsanpvolmagreR.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = dt.Rows[rowcnt][8].ToString();
                        TampsanpvolmagreR.Attributes.Append(attributeprkwh1);
                        tamprtcmagre.AppendChild(TampsanpvolmagreR);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P2-2-1-1-0";
                        Tampsanpcurrmagre.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "A";
                        Tampsanpcurrmagre.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = dt.Rows[rowcnt][5].ToString();
                        Tampsanpcurrmagre.Attributes.Append(attributeprkwh1);
                        tamprtcmagre.AppendChild(Tampsanpcurrmagre);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P2-2-2-1-0";
                        TampsanpcurrmagreR.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "A";
                        TampsanpcurrmagreR.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = dt.Rows[rowcnt][9].ToString();
                        TampsanpcurrmagreR.Attributes.Append(attributeprkwh1);
                        tamprtcmagre.AppendChild(TampsanpcurrmagreR);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P7-1-18-0-0";
                        Tampsanpkwhmagre.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "k";
                        Tampsanpkwhmagre.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = dt.Rows[rowcnt][3].ToString();
                        Tampsanpkwhmagre.Attributes.Append(attributeprkwh1);
                        tamprtcmagre.AppendChild(Tampsanpkwhmagre);
                    }
                    if (dt.Rows[rowcnt][0].ToString() == "Phase-R CT reverse" && dt.Rows[rowcnt][1].ToString() == "Occurrence")
                    {
                        attributert = xml_doc.CreateAttribute("CODE");
                        attributert.Value = dt.Rows[rowcnt][6].ToString();
                        tamprtcRCTREVoc.Attributes.Append(attributert);
                        attributeprkwh1 = xml_doc.CreateAttribute("STATUS");
                        attributeprkwh1.Value = "0";
                        tamprtcRCTREVoc.Attributes.Append(attributeprkwh1);
                        attribute1rt = xml_doc.CreateAttribute("TIME");
                        attribute1rt.Value = dt.Rows[rowcnt][2].ToString();
                        tamprtcRCTREVoc.Attributes.Append(attribute1rt);
                        tampevent.AppendChild(tamprtcRCTREVoc);

                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P1-2-1-1-0";
                        TampsanpvolRCTREVoc.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "V";
                        TampsanpvolRCTREVoc.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = dt.Rows[rowcnt][4].ToString();
                        TampsanpvolRCTREVoc.Attributes.Append(attributeprkwh1);
                        tamprtcRCTREVoc.AppendChild(TampsanpvolRCTREVoc);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P1-2-2-1-0";
                        TampsanpvolRCTREVocR.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "Vr";
                        TampsanpvolRCTREVocR.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = dt.Rows[rowcnt][8].ToString();
                        TampsanpvolRCTREVocR.Attributes.Append(attributeprkwh1);
                        tamprtcRCTREVoc.AppendChild(TampsanpvolRCTREVocR);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P2-2-1-1-0";
                        TampsanpcurrRCTREVoc.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "A";
                        TampsanpcurrRCTREVoc.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = dt.Rows[rowcnt][5].ToString();
                        TampsanpcurrRCTREVoc.Attributes.Append(attributeprkwh1);
                        tamprtcRCTREVoc.AppendChild(TampsanpcurrRCTREVoc);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P2-2-2-1-0";
                        TampsanpcurrRCTREVocR.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "A";
                        TampsanpcurrRCTREVocR.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = dt.Rows[rowcnt][9].ToString();
                        TampsanpcurrRCTREVocR.Attributes.Append(attributeprkwh1);
                        tamprtcRCTREVoc.AppendChild(TampsanpcurrRCTREVocR);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P7-1-18-0-0";
                        TampsanpkwhRCTREVoc.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "k";
                        TampsanpkwhRCTREVoc.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = dt.Rows[rowcnt][3].ToString();
                        TampsanpkwhRCTREVoc.Attributes.Append(attributeprkwh1);
                        tamprtcRCTREVoc.AppendChild(TampsanpkwhRCTREVoc);
                    }
                    if (dt.Rows[rowcnt][0].ToString() == "Phase-R CT reverse" && dt.Rows[rowcnt][1].ToString() == "Restoration")
                    {
                        attributert = xml_doc.CreateAttribute("CODE");
                        attributert.Value = dt.Rows[rowcnt][6].ToString();
                        // tamprtcrevre.Attributes.Append(attributert);
                        tamprtcRCTREVre.Attributes.Append(attributert);
                        attributeprkwh1 = xml_doc.CreateAttribute("STATUS");
                        attributeprkwh1.Value = "1";
                        // tamprtcrevre.Attributes.Append(attributeprkwh1);
                        tamprtcRCTREVre.Attributes.Append(attributeprkwh1);
                        attribute1rt = xml_doc.CreateAttribute("TIME");
                        attribute1rt.Value = dt.Rows[rowcnt][2].ToString();
                        // tamprtcrevre.Attributes.Append(attribute1rt);
                        tamprtcRCTREVre.Attributes.Append(attribute1rt);
                        // tampevent.AppendChild(tamprtcrevre);
                        tampevent.AppendChild(tamprtcRCTREVre);


                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P1-2-1-1-0";
                        TampsanpvolRCTREVre.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "V";
                        TampsanpvolRCTREVre.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = dt.Rows[rowcnt][4].ToString();
                        TampsanpvolRCTREVre.Attributes.Append(attributeprkwh1);
                        tamprtcRCTREVre.AppendChild(TampsanpvolRCTREVre);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P1-2-2-1-0";
                        TampsanpvolRCTREVreR.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "Vr";
                        TampsanpvolRCTREVreR.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = dt.Rows[rowcnt][8].ToString();
                        TampsanpvolRCTREVreR.Attributes.Append(attributeprkwh1);
                        tamprtcRCTREVre.AppendChild(TampsanpvolRCTREVreR);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P2-2-1-1-0";
                        TampsanpcurrRCTREVre.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "A";
                        TampsanpcurrRCTREVre.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = dt.Rows[rowcnt][5].ToString();
                        TampsanpcurrRCTREVre.Attributes.Append(attributeprkwh1);
                        tamprtcRCTREVre.AppendChild(TampsanpcurrRCTREVre);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P2-2-2-1-0";
                        TampsanpcurrRCTREVreR.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "A";
                        TampsanpcurrRCTREVreR.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = dt.Rows[rowcnt][9].ToString();
                        TampsanpcurrRCTREVreR.Attributes.Append(attributeprkwh1);
                        tamprtcRCTREVre.AppendChild(TampsanpcurrRCTREVreR);
                        //

                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P7-1-18-0-0";
                        TampsanpkwhRCTREVre.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "k";
                        TampsanpkwhRCTREVre.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = dt.Rows[rowcnt][3].ToString();
                        TampsanpkwhRCTREVre.Attributes.Append(attributeprkwh1);
                        tamprtcRCTREVre.AppendChild(TampsanpkwhRCTREVre);
                    }/////////////
                    if (dt.Rows[rowcnt][0].ToString() == "Phase-Y CT reverse" && dt.Rows[rowcnt][1].ToString() == "Occurrence")
                    {
                        attributert = xml_doc.CreateAttribute("CODE");
                        attributert.Value = dt.Rows[rowcnt][6].ToString();
                        tamprtcYCTREVoc.Attributes.Append(attributert);
                        attributeprkwh1 = xml_doc.CreateAttribute("STATUS");
                        attributeprkwh1.Value = "0";
                        tamprtcYCTREVoc.Attributes.Append(attributeprkwh1);
                        attribute1rt = xml_doc.CreateAttribute("TIME");
                        attribute1rt.Value = dt.Rows[rowcnt][2].ToString();
                        tamprtcYCTREVoc.Attributes.Append(attribute1rt);
                        tampevent.AppendChild(tamprtcYCTREVoc);

                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P1-2-1-1-0";
                        TampsanpvolYCTREVoc.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "V";
                        TampsanpvolYCTREVoc.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = dt.Rows[rowcnt][4].ToString();
                        TampsanpvolYCTREVoc.Attributes.Append(attributeprkwh1);
                        tamprtcYCTREVoc.AppendChild(TampsanpvolYCTREVoc);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P1-2-2-1-0";
                        TampsanpvolYCTREVocR.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "Vr";
                        TampsanpvolYCTREVocR.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = dt.Rows[rowcnt][8].ToString();
                        TampsanpvolYCTREVocR.Attributes.Append(attributeprkwh1);
                        tamprtcYCTREVoc.AppendChild(TampsanpvolYCTREVocR);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P2-2-1-1-0";
                        TampsanpcurrYCTREVoc.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "A";
                        TampsanpcurrYCTREVoc.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = dt.Rows[rowcnt][5].ToString();
                        TampsanpcurrYCTREVoc.Attributes.Append(attributeprkwh1);
                        tamprtcYCTREVoc.AppendChild(TampsanpcurrYCTREVoc);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P2-2-2-1-0";
                        TampsanpcurrYCTREVocR.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "A";
                        TampsanpcurrYCTREVocR.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = dt.Rows[rowcnt][9].ToString();
                        TampsanpcurrYCTREVocR.Attributes.Append(attributeprkwh1);
                        tamprtcYCTREVoc.AppendChild(TampsanpcurrYCTREVocR);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P7-1-18-0-0";
                        TampsanpkwhYCTREVoc.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "k";
                        TampsanpkwhYCTREVoc.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = dt.Rows[rowcnt][3].ToString();
                        TampsanpkwhYCTREVoc.Attributes.Append(attributeprkwh1);
                        tamprtcYCTREVoc.AppendChild(TampsanpkwhYCTREVoc);
                    }
                    if (dt.Rows[rowcnt][0].ToString() == "Phase-Y CT reverse" && dt.Rows[rowcnt][1].ToString() == "Restoration")
                    {
                        attributert = xml_doc.CreateAttribute("CODE");
                        attributert.Value = dt.Rows[rowcnt][6].ToString();
                        tamprtcYCTREVre.Attributes.Append(attributert);
                        attributeprkwh1 = xml_doc.CreateAttribute("STATUS");
                        attributeprkwh1.Value = "1";
                        tamprtcYCTREVre.Attributes.Append(attributeprkwh1);
                        attribute1rt = xml_doc.CreateAttribute("TIME");
                        attribute1rt.Value = dt.Rows[rowcnt][2].ToString();
                        tamprtcYCTREVre.Attributes.Append(attribute1rt);
                        tampevent.AppendChild(tamprtcYCTREVre);

                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P1-2-1-1-0";
                        TampsanpvolYCTREVre.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "V";
                        TampsanpvolYCTREVre.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = dt.Rows[rowcnt][4].ToString();
                        TampsanpvolYCTREVre.Attributes.Append(attributeprkwh1);
                        tamprtcYCTREVre.AppendChild(TampsanpvolYCTREVre);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P1-2-2-1-0";
                        TampsanpvolYCTREVreR.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "Vr";
                        TampsanpvolYCTREVreR.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = dt.Rows[rowcnt][8].ToString();
                        TampsanpvolYCTREVreR.Attributes.Append(attributeprkwh1);
                        tamprtcYCTREVre.AppendChild(TampsanpvolYCTREVreR);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P2-2-1-1-0";
                        TampsanpcurrYCTREVre.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "A";
                        TampsanpcurrYCTREVre.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = dt.Rows[rowcnt][5].ToString();
                        TampsanpcurrYCTREVre.Attributes.Append(attributeprkwh1);
                        tamprtcYCTREVre.AppendChild(TampsanpcurrYCTREVre);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P2-2-2-1-0";
                        TampsanpcurrYCTREVreR.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "A";
                        TampsanpcurrYCTREVreR.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = dt.Rows[rowcnt][9].ToString();
                        TampsanpcurrYCTREVreR.Attributes.Append(attributeprkwh1);
                        tamprtcYCTREVre.AppendChild(TampsanpcurrYCTREVreR);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P7-1-18-0-0";
                        TampsanpkwhYCTREVre.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "k";
                        TampsanpkwhYCTREVre.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = dt.Rows[rowcnt][3].ToString();
                        TampsanpkwhYCTREVre.Attributes.Append(attributeprkwh1);
                        tamprtcYCTREVre.AppendChild(TampsanpkwhYCTREVre);
                    }
                    if (dt.Rows[rowcnt][0].ToString() == "Phase-B CT reverse" && dt.Rows[rowcnt][1].ToString() == "Occurrence")
                    {
                        attributert = xml_doc.CreateAttribute("CODE");
                        attributert.Value = dt.Rows[rowcnt][6].ToString();
                        tamprtcBCTREVoc.Attributes.Append(attributert);
                        attributeprkwh1 = xml_doc.CreateAttribute("STATUS");
                        attributeprkwh1.Value = "0";
                        tamprtcBCTREVoc.Attributes.Append(attributeprkwh1);
                        attribute1rt = xml_doc.CreateAttribute("TIME");
                        attribute1rt.Value = dt.Rows[rowcnt][2].ToString();
                        tamprtcBCTREVoc.Attributes.Append(attribute1rt);
                        tampevent.AppendChild(tamprtcBCTREVoc);

                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P1-2-1-1-0";
                        TampsanpvolBCTREVoc.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "V";
                        TampsanpvolBCTREVoc.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = dt.Rows[rowcnt][4].ToString();
                        TampsanpvolBCTREVoc.Attributes.Append(attributeprkwh1);
                        tamprtcBCTREVoc.AppendChild(TampsanpvolBCTREVoc);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P1-2-2-1-0";
                        TampsanpvolBCTREVocR.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "Vr";
                        TampsanpvolBCTREVocR.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = dt.Rows[rowcnt][8].ToString();
                        TampsanpvolBCTREVocR.Attributes.Append(attributeprkwh1);
                        tamprtcBCTREVoc.AppendChild(TampsanpvolBCTREVocR);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P2-2-1-1-0";
                        TampsanpcurrBCTREVoc.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "A";
                        TampsanpcurrBCTREVoc.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = dt.Rows[rowcnt][5].ToString();
                        TampsanpcurrBCTREVoc.Attributes.Append(attributeprkwh1);
                        tamprtcBCTREVoc.AppendChild(TampsanpcurrBCTREVoc);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P2-2-2-1-0";
                        TampsanpcurrBCTREVocR.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "A";
                        TampsanpcurrBCTREVocR.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = dt.Rows[rowcnt][9].ToString();
                        TampsanpcurrBCTREVocR.Attributes.Append(attributeprkwh1);
                        tamprtcBCTREVoc.AppendChild(TampsanpcurrBCTREVocR);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P7-1-18-0-0";
                        TampsanpkwhBCTREVoc.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "k";
                        TampsanpkwhBCTREVoc.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = dt.Rows[rowcnt][3].ToString();
                        TampsanpkwhBCTREVoc.Attributes.Append(attributeprkwh1);
                        tamprtcBCTREVoc.AppendChild(TampsanpkwhBCTREVoc);
                    }
                    if (dt.Rows[rowcnt][0].ToString() == "Phase-B CT reverse" && dt.Rows[rowcnt][1].ToString() == "Restoration")
                    {
                        attributert = xml_doc.CreateAttribute("CODE");
                        attributert.Value = dt.Rows[rowcnt][6].ToString();
                        tamprtcBCTREVre.Attributes.Append(attributert);
                        attributeprkwh1 = xml_doc.CreateAttribute("STATUS");
                        attributeprkwh1.Value = "1";
                        tamprtcBCTREVre.Attributes.Append(attributeprkwh1);
                        attribute1rt = xml_doc.CreateAttribute("TIME");
                        attribute1rt.Value = dt.Rows[rowcnt][2].ToString();
                        tamprtcBCTREVre.Attributes.Append(attribute1rt);
                        tampevent.AppendChild(tamprtcBCTREVre);

                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P1-2-1-1-0";
                        TampsanpvolBCTREVre.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "V";
                        TampsanpvolBCTREVre.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = dt.Rows[rowcnt][4].ToString();
                        TampsanpvolBCTREVre.Attributes.Append(attributeprkwh1);
                        tamprtcBCTREVre.AppendChild(TampsanpvolBCTREVre);
                        //

                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P1-2-2-1-0";
                        TampsanpvolBCTREVreR.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "Vr";
                        TampsanpvolBCTREVreR.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = dt.Rows[rowcnt][8].ToString();
                        TampsanpvolBCTREVreR.Attributes.Append(attributeprkwh1);
                        tamprtcBCTREVre.AppendChild(TampsanpvolBCTREVreR);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P2-2-1-1-0";
                        TampsanpcurrBCTREVre.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "A";
                        TampsanpcurrBCTREVre.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = dt.Rows[rowcnt][5].ToString();
                        TampsanpcurrBCTREVre.Attributes.Append(attributeprkwh1);
                        tamprtcBCTREVre.AppendChild(TampsanpcurrBCTREVre);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P2-2-2-1-0";
                        TampsanpcurrBCTREVreR.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "A";
                        TampsanpcurrBCTREVreR.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = dt.Rows[rowcnt][9].ToString();
                        TampsanpcurrBCTREVreR.Attributes.Append(attributeprkwh1);
                        tamprtcBCTREVre.AppendChild(TampsanpcurrBCTREVreR);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P7-1-18-0-0";
                        TampsanpkwhBCTREVre.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "k";
                        TampsanpkwhBCTREVre.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = dt.Rows[rowcnt][3].ToString();
                        TampsanpkwhBCTREVre.Attributes.Append(attributeprkwh1);
                        tamprtcBCTREVre.AppendChild(TampsanpkwhBCTREVre);
                    }
                    if (dt.Rows[rowcnt][0].ToString() == "Phase-R CT open" && dt.Rows[rowcnt][1].ToString() == "Occurrence")
                    {
                        attributert = xml_doc.CreateAttribute("CODE");
                        attributert.Value = dt.Rows[rowcnt][6].ToString();
                        tamprtcRCTOPoc.Attributes.Append(attributert);
                        attributeprkwh1 = xml_doc.CreateAttribute("STATUS");
                        attributeprkwh1.Value = "0";
                        tamprtcRCTOPoc.Attributes.Append(attributeprkwh1);
                        attribute1rt = xml_doc.CreateAttribute("TIME");
                        attribute1rt.Value = dt.Rows[rowcnt][2].ToString();
                        tamprtcRCTOPoc.Attributes.Append(attribute1rt);
                        tampevent.AppendChild(tamprtcRCTOPoc);

                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P1-2-1-1-0";
                        TampsanpvolRCTOPoc.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "V";
                        TampsanpvolRCTOPoc.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = dt.Rows[rowcnt][4].ToString();
                        TampsanpvolRCTOPoc.Attributes.Append(attributeprkwh1);
                        tamprtcRCTOPoc.AppendChild(TampsanpvolRCTOPoc);
                        //

                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P1-2-2-1-0";
                        TampsanpvolRCTOPocR.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "Vr";
                        TampsanpvolRCTOPocR.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = dt.Rows[rowcnt][8].ToString();
                        TampsanpvolRCTOPocR.Attributes.Append(attributeprkwh1);
                        tamprtcRCTOPoc.AppendChild(TampsanpvolRCTOPocR);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P2-2-1-1-0";
                        TampsanpcurrRCTOPoc.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "A";
                        TampsanpcurrRCTOPoc.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = dt.Rows[rowcnt][5].ToString();
                        TampsanpcurrRCTOPoc.Attributes.Append(attributeprkwh1);
                        tamprtcRCTOPoc.AppendChild(TampsanpcurrRCTOPoc);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P2-2-2-1-0";
                        TampsanpcurrRCTOPocR.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "A";
                        TampsanpcurrRCTOPocR.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = dt.Rows[rowcnt][9].ToString();
                        TampsanpcurrRCTOPocR.Attributes.Append(attributeprkwh1);
                        tamprtcRCTOPoc.AppendChild(TampsanpcurrRCTOPocR);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P7-1-18-0-0";
                        TampsanpkwhRCTOPoc.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "k";
                        TampsanpkwhRCTOPoc.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = dt.Rows[rowcnt][3].ToString();
                        TampsanpkwhRCTOPoc.Attributes.Append(attributeprkwh1);
                        tamprtcRCTOPoc.AppendChild(TampsanpkwhRCTOPoc);
                    }
                    if (dt.Rows[rowcnt][0].ToString() == "Phase-R CT open" && dt.Rows[rowcnt][1].ToString() == "Restoration")
                    {
                        attributert = xml_doc.CreateAttribute("CODE");
                        attributert.Value = dt.Rows[rowcnt][6].ToString();
                        tamprtcRCTOPre.Attributes.Append(attributert);
                        attributeprkwh1 = xml_doc.CreateAttribute("STATUS");
                        attributeprkwh1.Value = "1";
                        tamprtcRCTOPre.Attributes.Append(attributeprkwh1);
                        attribute1rt = xml_doc.CreateAttribute("TIME");
                        attribute1rt.Value = dt.Rows[rowcnt][2].ToString();
                        tamprtcRCTOPre.Attributes.Append(attribute1rt);
                        tampevent.AppendChild(tamprtcRCTOPre);

                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P1-2-1-1-0";
                        TampsanpvolRCTOPre.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "V";
                        TampsanpvolRCTOPre.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = dt.Rows[rowcnt][4].ToString();
                        TampsanpvolRCTOPre.Attributes.Append(attributeprkwh1);
                        tamprtcRCTOPre.AppendChild(TampsanpvolRCTOPre);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P1-2-2-1-0";
                        TampsanpvolRCTOPreR.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "Vr";
                        TampsanpvolRCTOPreR.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = dt.Rows[rowcnt][8].ToString();
                        TampsanpvolRCTOPreR.Attributes.Append(attributeprkwh1);
                        tamprtcRCTOPre.AppendChild(TampsanpvolRCTOPreR);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P2-2-1-1-0";
                        TampsanpcurrRCTOPre.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "A";
                        TampsanpcurrRCTOPre.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = dt.Rows[rowcnt][5].ToString();
                        TampsanpcurrRCTOPre.Attributes.Append(attributeprkwh1);
                        tamprtcRCTOPre.AppendChild(TampsanpcurrRCTOPre);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P2-2-2-1-0";
                        TampsanpcurrRCTOPreR.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "A";
                        TampsanpcurrRCTOPreR.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = dt.Rows[rowcnt][9].ToString();
                        TampsanpcurrRCTOPreR.Attributes.Append(attributeprkwh1);
                        tamprtcRCTOPre.AppendChild(TampsanpcurrRCTOPreR);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P7-1-18-0-0";
                        TampsanpkwhRCTOPre.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "k";
                        TampsanpkwhRCTOPre.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = dt.Rows[rowcnt][3].ToString();
                        TampsanpkwhRCTOPre.Attributes.Append(attributeprkwh1);
                        tamprtcRCTOPre.AppendChild(TampsanpkwhRCTOPre);
                    }
                    if (dt.Rows[rowcnt][0].ToString() == "Phase-Y CT open" && dt.Rows[rowcnt][1].ToString() == "Occurrence")
                    {
                        attributert = xml_doc.CreateAttribute("CODE");
                        attributert.Value = dt.Rows[rowcnt][6].ToString();
                        tamprtcYCTOPoc.Attributes.Append(attributert);
                        attributeprkwh1 = xml_doc.CreateAttribute("STATUS");
                        attributeprkwh1.Value = "0";
                        tamprtcYCTOPoc.Attributes.Append(attributeprkwh1);
                        attribute1rt = xml_doc.CreateAttribute("TIME");
                        attribute1rt.Value = dt.Rows[rowcnt][2].ToString();
                        tamprtcYCTOPoc.Attributes.Append(attribute1rt);
                        tampevent.AppendChild(tamprtcYCTOPoc);

                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P1-2-1-1-0";
                        TampsanpvolYCTOPoc.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "V";
                        TampsanpvolYCTOPoc.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = dt.Rows[rowcnt][4].ToString();
                        TampsanpvolYCTOPoc.Attributes.Append(attributeprkwh1);
                        tamprtcYCTOPoc.AppendChild(TampsanpvolYCTOPoc);
                        //

                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P1-2-2-1-0";
                        TampsanpvolYCTOPocR.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "Vr";
                        TampsanpvolYCTOPocR.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = dt.Rows[rowcnt][8].ToString();
                        TampsanpvolYCTOPocR.Attributes.Append(attributeprkwh1);
                        tamprtcYCTOPoc.AppendChild(TampsanpvolYCTOPocR);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P2-2-1-1-0";
                        TampsanpcurrYCTOPoc.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "A";
                        TampsanpcurrYCTOPoc.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = dt.Rows[rowcnt][5].ToString();
                        TampsanpcurrYCTOPoc.Attributes.Append(attributeprkwh1);
                        tamprtcYCTOPoc.AppendChild(TampsanpcurrYCTOPoc);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P2-2-2-1-0";
                        TampsanpcurrYCTOPocR.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "A";
                        TampsanpcurrYCTOPocR.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = dt.Rows[rowcnt][9].ToString();
                        TampsanpcurrYCTOPocR.Attributes.Append(attributeprkwh1);
                        tamprtcYCTOPoc.AppendChild(TampsanpcurrYCTOPocR);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P7-1-18-0-0";
                        TampsanpkwhYCTOPoc.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "k";
                        TampsanpkwhYCTOPoc.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = dt.Rows[rowcnt][3].ToString();
                        TampsanpkwhYCTOPoc.Attributes.Append(attributeprkwh1);
                        tamprtcYCTOPoc.AppendChild(TampsanpkwhYCTOPoc);
                    }
                    if (dt.Rows[rowcnt][0].ToString() == "Phase-Y CT open" && dt.Rows[rowcnt][1].ToString() == "Restoration")
                    {
                        attributert = xml_doc.CreateAttribute("CODE");
                        attributert.Value = dt.Rows[rowcnt][6].ToString();
                        tamprtcYCTOPre.Attributes.Append(attributert);
                        attributeprkwh1 = xml_doc.CreateAttribute("STATUS");
                        attributeprkwh1.Value = "1";
                        tamprtcYCTOPre.Attributes.Append(attributeprkwh1);
                        attribute1rt = xml_doc.CreateAttribute("TIME");
                        attribute1rt.Value = dt.Rows[rowcnt][2].ToString();
                        tamprtcYCTOPre.Attributes.Append(attribute1rt);
                        tampevent.AppendChild(tamprtcYCTOPre);

                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P1-2-1-1-0";
                        TampsanpvolYCTOPre.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "V";
                        TampsanpvolYCTOPre.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = dt.Rows[rowcnt][4].ToString();
                        TampsanpvolYCTOPre.Attributes.Append(attributeprkwh1);
                        tamprtcYCTOPre.AppendChild(TampsanpvolYCTOPre);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P1-2-2-1-0";
                        TampsanpvolYCTOPreR.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "Vr";
                        TampsanpvolYCTOPreR.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = dt.Rows[rowcnt][8].ToString();
                        TampsanpvolYCTOPreR.Attributes.Append(attributeprkwh1);
                        tamprtcYCTOPre.AppendChild(TampsanpvolYCTOPreR);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P2-2-1-1-0";
                        TampsanpcurrYCTOPre.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "A";
                        TampsanpcurrYCTOPre.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = dt.Rows[rowcnt][5].ToString();
                        TampsanpcurrYCTOPre.Attributes.Append(attributeprkwh1);
                        tamprtcYCTOPre.AppendChild(TampsanpcurrYCTOPre);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P2-2-2-1-0";
                        TampsanpcurrYCTOPreR.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "A";
                        TampsanpcurrYCTOPreR.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = dt.Rows[rowcnt][9].ToString();
                        TampsanpcurrYCTOPreR.Attributes.Append(attributeprkwh1);
                        tamprtcYCTOPre.AppendChild(TampsanpcurrYCTOPreR);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P7-1-18-0-0";
                        TampsanpkwhYCTOPre.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "k";
                        TampsanpkwhYCTOPre.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = dt.Rows[rowcnt][3].ToString();
                        TampsanpkwhYCTOPre.Attributes.Append(attributeprkwh1);
                        tamprtcYCTOPre.AppendChild(TampsanpkwhYCTOPre);
                    }
                    if (dt.Rows[rowcnt][0].ToString() == "Phase-B CT open" && dt.Rows[rowcnt][1].ToString() == "Occurrence")
                    {
                        attributert = xml_doc.CreateAttribute("CODE");
                        attributert.Value = dt.Rows[rowcnt][6].ToString();
                        tamprtcBCTOPoc.Attributes.Append(attributert);
                        attributeprkwh1 = xml_doc.CreateAttribute("STATUS");
                        attributeprkwh1.Value = "0";
                        tamprtcBCTOPoc.Attributes.Append(attributeprkwh1);
                        attribute1rt = xml_doc.CreateAttribute("TIME");
                        attribute1rt.Value = dt.Rows[rowcnt][2].ToString();
                        tamprtcBCTOPoc.Attributes.Append(attribute1rt);
                        tampevent.AppendChild(tamprtcBCTOPoc);

                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P1-2-1-1-0";
                        TampsanpvolBCTOPoc.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "V";
                        TampsanpvolBCTOPoc.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = dt.Rows[rowcnt][4].ToString();
                        TampsanpvolBCTOPoc.Attributes.Append(attributeprkwh1);
                        tamprtcBCTOPoc.AppendChild(TampsanpvolBCTOPoc);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P1-2-2-1-0";
                        TampsanpvolBCTOPocR.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "Vr";
                        TampsanpvolBCTOPocR.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = dt.Rows[rowcnt][8].ToString();
                        TampsanpvolBCTOPocR.Attributes.Append(attributeprkwh1);
                        tamprtcBCTOPoc.AppendChild(TampsanpvolBCTOPocR);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P2-2-1-1-0";
                        TampsanpcurrBCTOPoc.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "A";
                        TampsanpcurrBCTOPoc.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = dt.Rows[rowcnt][5].ToString();
                        TampsanpcurrBCTOPoc.Attributes.Append(attributeprkwh1);
                        tamprtcBCTOPoc.AppendChild(TampsanpcurrBCTOPoc);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P2-2-2-1-0";
                        TampsanpcurrBCTOPocR.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "A";
                        TampsanpcurrBCTOPocR.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = dt.Rows[rowcnt][9].ToString();
                        TampsanpcurrBCTOPocR.Attributes.Append(attributeprkwh1);
                        tamprtcBCTOPoc.AppendChild(TampsanpcurrBCTOPocR);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P7-1-18-0-0";
                        TampsanpkwhBCTOPoc.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "k";
                        TampsanpkwhBCTOPoc.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = dt.Rows[rowcnt][3].ToString();
                        TampsanpkwhBCTOPoc.Attributes.Append(attributeprkwh1);
                        tamprtcBCTOPoc.AppendChild(TampsanpkwhBCTOPoc);
                    }
                    if (dt.Rows[rowcnt][0].ToString() == "Phase-B CT open" && dt.Rows[rowcnt][1].ToString() == "Restoration")
                    {
                        attributert = xml_doc.CreateAttribute("CODE");
                        attributert.Value = dt.Rows[rowcnt][6].ToString();
                        tamprtcBCTOPre.Attributes.Append(attributert);
                        attributeprkwh1 = xml_doc.CreateAttribute("STATUS");
                        attributeprkwh1.Value = "1";
                        tamprtcBCTOPre.Attributes.Append(attributeprkwh1);
                        attribute1rt = xml_doc.CreateAttribute("TIME");
                        attribute1rt.Value = dt.Rows[rowcnt][2].ToString();
                        tamprtcBCTOPre.Attributes.Append(attribute1rt);
                        tampevent.AppendChild(tamprtcBCTOPre);

                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P1-2-1-1-0";
                        TampsanpvolBCTOPre.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "V";
                        TampsanpvolBCTOPre.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = dt.Rows[rowcnt][4].ToString();
                        TampsanpvolBCTOPre.Attributes.Append(attributeprkwh1);
                        tamprtcBCTOPre.AppendChild(TampsanpvolBCTOPre);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P1-2-2-1-0";
                        TampsanpvolBCTOPreR.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "Vr";
                        TampsanpvolBCTOPreR.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = dt.Rows[rowcnt][8].ToString();
                        TampsanpvolBCTOPreR.Attributes.Append(attributeprkwh1);
                        tamprtcBCTOPre.AppendChild(TampsanpvolBCTOPreR);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P2-2-1-1-0";
                        TampsanpcurrBCTOPre.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "A";
                        TampsanpcurrBCTOPre.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = dt.Rows[rowcnt][5].ToString();
                        TampsanpcurrBCTOPre.Attributes.Append(attributeprkwh1);
                        tamprtcBCTOPre.AppendChild(TampsanpcurrBCTOPre);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P2-2-2-1-0";
                        TampsanpcurrBCTOPreR.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "A";
                        TampsanpcurrBCTOPreR.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = dt.Rows[rowcnt][9].ToString();
                        TampsanpcurrBCTOPreR.Attributes.Append(attributeprkwh1);
                        tamprtcBCTOPre.AppendChild(TampsanpcurrBCTOPreR);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P7-1-18-0-0";
                        TampsanpkwhBCTOPre.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "k";
                        TampsanpkwhBCTOPre.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = dt.Rows[rowcnt][3].ToString();
                        TampsanpkwhBCTOPre.Attributes.Append(attributeprkwh1);
                        tamprtcBCTOPre.AppendChild(TampsanpkwhBCTOPre);
                    }
                    if (dt.Rows[rowcnt][0].ToString() == "Very Low PF" && dt.Rows[rowcnt][1].ToString() == "Occurrence")
                    {
                        attributert = xml_doc.CreateAttribute("CODE");
                        attributert.Value = dt.Rows[rowcnt][6].ToString();
                        tamprtcLPFoc.Attributes.Append(attributert);
                        attributeprkwh1 = xml_doc.CreateAttribute("STATUS");
                        attributeprkwh1.Value = "0";
                        tamprtcLPFoc.Attributes.Append(attributeprkwh1);
                        attribute1rt = xml_doc.CreateAttribute("TIME");
                        attribute1rt.Value = dt.Rows[rowcnt][2].ToString();
                        tamprtcLPFoc.Attributes.Append(attribute1rt);
                        tampevent.AppendChild(tamprtcLPFoc);

                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P1-2-1-1-0";
                        TampsanpvolLPFoc.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "V";
                        TampsanpvolLPFoc.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = dt.Rows[rowcnt][4].ToString();
                        TampsanpvolLPFoc.Attributes.Append(attributeprkwh1);
                        tamprtcLPFoc.AppendChild(TampsanpvolLPFoc);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P1-2-2-1-0";
                        TampsanpvolLPFocR.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "Vr";
                        TampsanpvolLPFocR.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = dt.Rows[rowcnt][8].ToString();
                        TampsanpvolLPFocR.Attributes.Append(attributeprkwh1);
                        tamprtcLPFoc.AppendChild(TampsanpvolLPFocR);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P2-2-1-1-0";
                        TampsanpcurrLPFoc.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "A";
                        TampsanpcurrLPFoc.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = dt.Rows[rowcnt][5].ToString();
                        TampsanpcurrLPFoc.Attributes.Append(attributeprkwh1);
                        tamprtcLPFoc.AppendChild(TampsanpcurrLPFoc);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P2-2-2-1-0";
                        TampsanpcurrLPFocR.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "A";
                        TampsanpcurrLPFocR.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = dt.Rows[rowcnt][9].ToString();
                        TampsanpcurrLPFocR.Attributes.Append(attributeprkwh1);
                        tamprtcLPFoc.AppendChild(TampsanpcurrLPFocR);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P7-1-18-0-0";
                        TampsanpkwhLPFoc.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "k";
                        TampsanpkwhLPFoc.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = dt.Rows[rowcnt][3].ToString();
                        TampsanpkwhLPFoc.Attributes.Append(attributeprkwh1);
                        tamprtcLPFoc.AppendChild(TampsanpkwhLPFoc);
                    }
                    if (dt.Rows[rowcnt][0].ToString() == "Very Low PF" && dt.Rows[rowcnt][1].ToString() == "Restoration")
                    {
                        attributert = xml_doc.CreateAttribute("CODE");
                        attributert.Value = dt.Rows[rowcnt][6].ToString();
                        tamprtcLPFre.Attributes.Append(attributert);
                        attributeprkwh1 = xml_doc.CreateAttribute("STATUS");
                        attributeprkwh1.Value = "1";
                        tamprtcLPFre.Attributes.Append(attributeprkwh1);
                        attribute1rt = xml_doc.CreateAttribute("TIME");
                        attribute1rt.Value = dt.Rows[rowcnt][2].ToString();
                        tamprtcLPFre.Attributes.Append(attribute1rt);
                        tampevent.AppendChild(tamprtcLPFre);

                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P1-2-1-1-0";
                        TampsanpvolLPFre.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "V";
                        TampsanpvolLPFre.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = dt.Rows[rowcnt][4].ToString();
                        TampsanpvolLPFre.Attributes.Append(attributeprkwh1);
                        tamprtcLPFre.AppendChild(TampsanpvolLPFre);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P1-2-2-1-0";
                        TampsanpvolLPFreR.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "Vr";
                        TampsanpvolLPFreR.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = dt.Rows[rowcnt][8].ToString();
                        TampsanpvolLPFreR.Attributes.Append(attributeprkwh1);
                        tamprtcLPFre.AppendChild(TampsanpvolLPFreR);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P2-2-1-1-0";
                        TampsanpcurrLPFre.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "A";
                        TampsanpcurrLPFre.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = dt.Rows[rowcnt][5].ToString();
                        TampsanpcurrLPFre.Attributes.Append(attributeprkwh1);
                        tamprtcLPFre.AppendChild(TampsanpcurrLPFre);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P2-2-2-1-0";
                        TampsanpcurrLPFreR.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "A";
                        TampsanpcurrLPFreR.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = dt.Rows[rowcnt][9].ToString();
                        TampsanpcurrLPFreR.Attributes.Append(attributeprkwh1);
                        tamprtcLPFre.AppendChild(TampsanpcurrLPFreR);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P7-1-18-0-0";
                        TampsanpkwhLPFre.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "k";
                        TampsanpkwhLPFre.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = dt.Rows[rowcnt][3].ToString();
                        TampsanpkwhLPFre.Attributes.Append(attributeprkwh1);
                        tamprtcLPFre.AppendChild(TampsanpkwhLPFre);
                    }
                    if (dt.Rows[rowcnt][0].ToString() == "CT byPass" && dt.Rows[rowcnt][1].ToString() == "Occurrence")
                    {
                        attributert = xml_doc.CreateAttribute("CODE");
                        attributert.Value = dt.Rows[rowcnt][6].ToString();
                        tamprtcCTBYPASSoc.Attributes.Append(attributert);
                        attributeprkwh1 = xml_doc.CreateAttribute("STATUS");
                        attributeprkwh1.Value = "0";
                        tamprtcCTBYPASSoc.Attributes.Append(attributeprkwh1);
                        attribute1rt = xml_doc.CreateAttribute("TIME");
                        attribute1rt.Value = dt.Rows[rowcnt][2].ToString();
                        tamprtcCTBYPASSoc.Attributes.Append(attribute1rt);
                        tampevent.AppendChild(tamprtcCTBYPASSoc);

                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P1-2-1-1-0";
                        TampsanpvolCTBYPASSoc.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "V";
                        TampsanpvolCTBYPASSoc.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = dt.Rows[rowcnt][4].ToString();
                        TampsanpvolCTBYPASSoc.Attributes.Append(attributeprkwh1);
                        tamprtcCTBYPASSoc.AppendChild(TampsanpvolCTBYPASSoc);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P1-2-2-1-0";
                        TampsanpvolCTBYPASSocR.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "Vr";
                        TampsanpvolCTBYPASSocR.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = dt.Rows[rowcnt][8].ToString();
                        TampsanpvolCTBYPASSocR.Attributes.Append(attributeprkwh1);
                        tamprtcCTBYPASSoc.AppendChild(TampsanpvolCTBYPASSocR);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P2-2-1-1-0";
                        TampsanpcurrCTBYPASSoc.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "A";
                        TampsanpcurrCTBYPASSoc.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = dt.Rows[rowcnt][5].ToString();
                        TampsanpcurrCTBYPASSoc.Attributes.Append(attributeprkwh1);
                        tamprtcCTBYPASSoc.AppendChild(TampsanpcurrCTBYPASSoc);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P2-2-2-1-0";
                        TampsanpcurrCTBYPASSocR.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "A";
                        TampsanpcurrCTBYPASSocR.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = dt.Rows[rowcnt][9].ToString();
                        TampsanpcurrCTBYPASSocR.Attributes.Append(attributeprkwh1);
                        tamprtcCTBYPASSoc.AppendChild(TampsanpcurrCTBYPASSocR);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P7-1-18-0-0";
                        TampsanpkwhCTBYPASSoc.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "k";
                        TampsanpkwhCTBYPASSoc.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = dt.Rows[rowcnt][3].ToString();
                        TampsanpkwhCTBYPASSoc.Attributes.Append(attributeprkwh1);
                        tamprtcCTBYPASSoc.AppendChild(TampsanpkwhCTBYPASSoc);
                    }
                    if (dt.Rows[rowcnt][0].ToString() == "CT byPass" && dt.Rows[rowcnt][1].ToString() == "Restoration")
                    {
                        attributert = xml_doc.CreateAttribute("CODE");
                        attributert.Value = dt.Rows[rowcnt][6].ToString();
                        tamprtcCTBYPASSre.Attributes.Append(attributert);
                        attributeprkwh1 = xml_doc.CreateAttribute("STATUS");
                        attributeprkwh1.Value = "1";
                        tamprtcCTBYPASSre.Attributes.Append(attributeprkwh1);
                        attribute1rt = xml_doc.CreateAttribute("TIME");
                        attribute1rt.Value = dt.Rows[rowcnt][2].ToString();
                        tamprtcCTBYPASSre.Attributes.Append(attribute1rt);
                        tampevent.AppendChild(tamprtcCTBYPASSre);

                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P1-2-1-1-0";
                        TampsanpvolCTBYPASSre.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "V";
                        TampsanpvolCTBYPASSre.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = dt.Rows[rowcnt][4].ToString();
                        TampsanpvolCTBYPASSre.Attributes.Append(attributeprkwh1);
                        tamprtcCTBYPASSre.AppendChild(TampsanpvolCTBYPASSre);
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        //
                        attributeprkwh2.Value = "P1-2-2-1-0";
                        TampsanpvolCTBYPASSreR.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "Vr";
                        TampsanpvolCTBYPASSreR.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = dt.Rows[rowcnt][8].ToString();
                        TampsanpvolCTBYPASSreR.Attributes.Append(attributeprkwh1);
                        tamprtcCTBYPASSre.AppendChild(TampsanpvolCTBYPASSreR);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P2-2-1-1-0";
                        TampsanpcurrCTBYPASSre.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "A";
                        TampsanpcurrCTBYPASSre.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = dt.Rows[rowcnt][5].ToString();
                        TampsanpcurrCTBYPASSre.Attributes.Append(attributeprkwh1);
                        tamprtcCTBYPASSre.AppendChild(TampsanpcurrCTBYPASSre);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P2-2-2-1-0";
                        TampsanpcurrCTBYPASSreR.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "A";
                        TampsanpcurrCTBYPASSreR.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = dt.Rows[rowcnt][8].ToString();
                        TampsanpcurrCTBYPASSreR.Attributes.Append(attributeprkwh1);
                        tamprtcCTBYPASSre.AppendChild(TampsanpcurrCTBYPASSreR);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P7-1-18-0-0";
                        TampsanpkwhCTBYPASSre.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "k";
                        TampsanpkwhCTBYPASSre.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = dt.Rows[rowcnt][3].ToString();
                        TampsanpkwhCTBYPASSre.Attributes.Append(attributeprkwh1);
                        tamprtcCTBYPASSre.AppendChild(TampsanpkwhCTBYPASSre);
                    }
                    if (dt.Rows[rowcnt][0].ToString() == "Over Current" && dt.Rows[rowcnt][1].ToString() == "Occurrence")
                    {
                        attributert = xml_doc.CreateAttribute("CODE");
                        attributert.Value = dt.Rows[rowcnt][6].ToString();
                        tamprtcOVERCURRoc.Attributes.Append(attributert);
                        attributeprkwh1 = xml_doc.CreateAttribute("STATUS");
                        attributeprkwh1.Value = "0";
                        tamprtcOVERCURRoc.Attributes.Append(attributeprkwh1);
                        attribute1rt = xml_doc.CreateAttribute("TIME");
                        attribute1rt.Value = dt.Rows[rowcnt][2].ToString();
                        tamprtcOVERCURRoc.Attributes.Append(attribute1rt);
                        tampevent.AppendChild(tamprtcOVERCURRoc);

                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P1-2-1-1-0";
                        TampsanpvolOVERCURRoc.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "V";
                        TampsanpvolOVERCURRoc.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = dt.Rows[rowcnt][4].ToString();
                        TampsanpvolOVERCURRoc.Attributes.Append(attributeprkwh1);
                        tamprtcOVERCURRoc.AppendChild(TampsanpvolOVERCURRoc);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P1-2-2-1-0";
                        TampsanpvolOVERCURRocR.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "Vr";
                        TampsanpvolOVERCURRocR.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = dt.Rows[rowcnt][8].ToString();
                        TampsanpvolOVERCURRocR.Attributes.Append(attributeprkwh1);
                        tamprtcOVERCURRoc.AppendChild(TampsanpvolOVERCURRocR);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P2-2-1-1-0";
                        TampsanpcurrOVERCURRoc.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "A";
                        TampsanpcurrOVERCURRoc.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = dt.Rows[rowcnt][5].ToString();
                        TampsanpcurrOVERCURRoc.Attributes.Append(attributeprkwh1);
                        tamprtcOVERCURRoc.AppendChild(TampsanpcurrOVERCURRoc);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P2-2-2-1-0";
                        TampsanpcurrOVERCURRocR.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "A";
                        TampsanpcurrOVERCURRocR.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = dt.Rows[rowcnt][9].ToString();
                        TampsanpcurrOVERCURRocR.Attributes.Append(attributeprkwh1);
                        tamprtcOVERCURRoc.AppendChild(TampsanpcurrOVERCURRocR);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P7-1-18-0-0";
                        TampsanpkwhOVERCURRoc.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "k";
                        TampsanpkwhOVERCURRoc.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = dt.Rows[rowcnt][3].ToString();
                        TampsanpkwhOVERCURRoc.Attributes.Append(attributeprkwh1);
                        tamprtcOVERCURRoc.AppendChild(TampsanpkwhOVERCURRoc);
                    }
                    if (dt.Rows[rowcnt][0].ToString() == "Over Current" && dt.Rows[rowcnt][1].ToString() == "Restoration")
                    {
                        attributert = xml_doc.CreateAttribute("CODE");
                        attributert.Value = dt.Rows[rowcnt][6].ToString();
                        tamprtcOVERCURRre.Attributes.Append(attributert);
                        attributeprkwh1 = xml_doc.CreateAttribute("STATUS");
                        attributeprkwh1.Value = "1";
                        tamprtcOVERCURRre.Attributes.Append(attributeprkwh1);
                        attribute1rt = xml_doc.CreateAttribute("TIME");
                        attribute1rt.Value = dt.Rows[rowcnt][2].ToString();
                        tamprtcOVERCURRre.Attributes.Append(attribute1rt);
                        tampevent.AppendChild(tamprtcOVERCURRre);

                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P1-2-1-1-0";
                        TampsanpvolOVERCURRre.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "V";
                        TampsanpvolOVERCURRre.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = dt.Rows[rowcnt][4].ToString();
                        TampsanpvolOVERCURRre.Attributes.Append(attributeprkwh1);
                        tamprtcOVERCURRre.AppendChild(TampsanpvolOVERCURRre);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P1-2-2-1-0";
                        TampsanpvolOVERCURRreR.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "Vr";
                        TampsanpvolOVERCURRreR.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = dt.Rows[rowcnt][8].ToString();
                        TampsanpvolOVERCURRreR.Attributes.Append(attributeprkwh1);
                        tamprtcOVERCURRre.AppendChild(TampsanpvolOVERCURRreR);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P2-2-1-1-0";
                        TampsanpcurrOVERCURRre.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "A";
                        TampsanpcurrOVERCURRre.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = dt.Rows[rowcnt][5].ToString();
                        TampsanpcurrOVERCURRre.Attributes.Append(attributeprkwh1);
                        tamprtcOVERCURRre.AppendChild(TampsanpcurrOVERCURRre);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P2-2-2-1-0";
                        TampsanpcurrOVERCURRreR.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "A";
                        TampsanpcurrOVERCURRreR.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = dt.Rows[rowcnt][9].ToString();
                        TampsanpcurrOVERCURRreR.Attributes.Append(attributeprkwh1);
                        tamprtcOVERCURRre.AppendChild(TampsanpcurrOVERCURRreR);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P7-1-18-0-0";
                        TampsanpkwhOVERCURRre.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "k";
                        TampsanpkwhOVERCURRre.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = dt.Rows[rowcnt][3].ToString();
                        TampsanpkwhOVERCURRre.Attributes.Append(attributeprkwh1);
                        tamprtcOVERCURRre.AppendChild(TampsanpkwhOVERCURRre);
                    }
                    if (dt.Rows[rowcnt][0].ToString() == "Over Voltage" && dt.Rows[rowcnt][1].ToString() == "Occurrence")
                    {
                        attributert = xml_doc.CreateAttribute("CODE");
                        attributert.Value = dt.Rows[rowcnt][6].ToString();
                        tamprtcOVERVOLToc.Attributes.Append(attributert);
                        attributeprkwh1 = xml_doc.CreateAttribute("STATUS");
                        attributeprkwh1.Value = "0";
                        tamprtcOVERVOLToc.Attributes.Append(attributeprkwh1);
                        attribute1rt = xml_doc.CreateAttribute("TIME");
                        attribute1rt.Value = dt.Rows[rowcnt][2].ToString();
                        tamprtcOVERVOLToc.Attributes.Append(attribute1rt);
                        tampevent.AppendChild(tamprtcOVERVOLToc);

                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P1-2-1-1-0";
                        TampsanpvolOVERVOLToc.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "V";
                        TampsanpvolOVERVOLToc.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = dt.Rows[rowcnt][4].ToString();
                        TampsanpvolOVERVOLToc.Attributes.Append(attributeprkwh1);
                        tamprtcOVERVOLToc.AppendChild(TampsanpvolOVERVOLToc);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P1-2-2-1-0";
                        TampsanpvolOVERVOLTocR.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "Vr";
                        TampsanpvolOVERVOLTocR.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = dt.Rows[rowcnt][8].ToString();
                        TampsanpvolOVERVOLTocR.Attributes.Append(attributeprkwh1);
                        tamprtcOVERVOLToc.AppendChild(TampsanpvolOVERVOLTocR);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P2-2-1-1-0";
                        TampsanpcurrOVERVOLToc.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "A";
                        TampsanpcurrOVERVOLToc.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = dt.Rows[rowcnt][5].ToString();
                        TampsanpcurrOVERVOLToc.Attributes.Append(attributeprkwh1);
                        tamprtcOVERVOLToc.AppendChild(TampsanpcurrOVERVOLToc);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P2-2-2-1-0";
                        TampsanpcurrOVERVOLTocR.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "A";
                        TampsanpcurrOVERVOLTocR.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = dt.Rows[rowcnt][9].ToString();
                        TampsanpcurrOVERVOLTocR.Attributes.Append(attributeprkwh1);
                        tamprtcOVERVOLToc.AppendChild(TampsanpcurrOVERVOLTocR);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P7-1-18-0-0";
                        TampsanpkwhOVERVOLToc.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "k";
                        TampsanpkwhOVERVOLToc.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = dt.Rows[rowcnt][3].ToString();
                        TampsanpkwhOVERVOLToc.Attributes.Append(attributeprkwh1);
                        tamprtcOVERVOLToc.AppendChild(TampsanpkwhOVERVOLToc);
                    }
                    if (dt.Rows[rowcnt][0].ToString() == "Over Voltage" && dt.Rows[rowcnt][1].ToString() == "Restoration")
                    {
                        attributert = xml_doc.CreateAttribute("CODE");
                        attributert.Value = dt.Rows[rowcnt][6].ToString();
                        tamprtcOVERVOLTre.Attributes.Append(attributert);
                        attributeprkwh1 = xml_doc.CreateAttribute("STATUS");
                        attributeprkwh1.Value = "1";
                        tamprtcOVERVOLTre.Attributes.Append(attributeprkwh1);
                        attribute1rt = xml_doc.CreateAttribute("TIME");
                        attribute1rt.Value = dt.Rows[rowcnt][2].ToString();
                        tamprtcOVERVOLTre.Attributes.Append(attribute1rt);
                        tampevent.AppendChild(tamprtcOVERVOLTre);

                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P1-2-1-1-0";
                        TampsanpvolOVERVOLTre.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "V";
                        TampsanpvolOVERVOLTre.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = dt.Rows[rowcnt][4].ToString();
                        TampsanpvolOVERVOLTre.Attributes.Append(attributeprkwh1);
                        tamprtcOVERVOLTre.AppendChild(TampsanpvolOVERVOLTre);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P1-2-2-1-0";
                        TampsanpvolOVERVOLTreR.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "Vr";
                        TampsanpvolOVERVOLTreR.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = dt.Rows[rowcnt][8].ToString();
                        TampsanpvolOVERVOLTreR.Attributes.Append(attributeprkwh1);
                        tamprtcOVERVOLTre.AppendChild(TampsanpvolOVERVOLTreR);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P2-2-1-1-0";
                        TampsanpcurrOVERVOLTre.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "A";
                        TampsanpcurrOVERVOLTre.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = dt.Rows[rowcnt][5].ToString();
                        TampsanpcurrOVERVOLTre.Attributes.Append(attributeprkwh1);
                        tamprtcOVERVOLTre.AppendChild(TampsanpcurrOVERVOLTre);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P2-2-2-1-0";
                        TampsanpcurrOVERVOLTreR.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "A";
                        TampsanpcurrOVERVOLTreR.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = dt.Rows[rowcnt][9].ToString();
                        TampsanpcurrOVERVOLTreR.Attributes.Append(attributeprkwh1);
                        tamprtcOVERVOLTre.AppendChild(TampsanpcurrOVERVOLTreR);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P7-1-18-0-0";
                        TampsanpkwhOVERVOLTre.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "k";
                        TampsanpkwhOVERVOLTre.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = dt.Rows[rowcnt][3].ToString();
                        TampsanpkwhOVERVOLTre.Attributes.Append(attributeprkwh1);
                        tamprtcOVERVOLTre.AppendChild(TampsanpkwhOVERVOLTre);
                    }
                    if (dt.Rows[rowcnt][0].ToString() == "Low Voltage" && dt.Rows[rowcnt][1].ToString() == "Occurrence")
                    {
                        attributert = xml_doc.CreateAttribute("CODE");
                        attributert.Value = dt.Rows[rowcnt][6].ToString();
                        tamprtcLowVOLToc.Attributes.Append(attributert);
                        attributeprkwh1 = xml_doc.CreateAttribute("STATUS");
                        attributeprkwh1.Value = "0";
                        tamprtcLowVOLToc.Attributes.Append(attributeprkwh1);
                        attribute1rt = xml_doc.CreateAttribute("TIME");
                        attribute1rt.Value = dt.Rows[rowcnt][2].ToString();
                        tamprtcLowVOLToc.Attributes.Append(attribute1rt);
                        tampevent.AppendChild(tamprtcLowVOLToc);

                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P1-2-1-1-0";
                        TampsanpvolLowVOLToc.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "V";
                        TampsanpvolLowVOLToc.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = dt.Rows[rowcnt][4].ToString();
                        TampsanpvolLowVOLToc.Attributes.Append(attributeprkwh1);
                        tamprtcLowVOLToc.AppendChild(TampsanpvolLowVOLToc);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P1-2-2-1-0";
                        TampsanpvolLowVOLTocR.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "Vr";
                        TampsanpvolLowVOLTocR.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = dt.Rows[rowcnt][8].ToString();
                        TampsanpvolLowVOLTocR.Attributes.Append(attributeprkwh1);
                        tamprtcLowVOLToc.AppendChild(TampsanpvolLowVOLTocR);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P2-2-1-1-0";
                        TampsanpcurrLowVOLToc.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "A";
                        TampsanpcurrLowVOLToc.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = dt.Rows[rowcnt][5].ToString();
                        TampsanpcurrLowVOLToc.Attributes.Append(attributeprkwh1);
                        tamprtcLowVOLToc.AppendChild(TampsanpcurrLowVOLToc);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P2-2-2-1-0";
                        TampsanpcurrLowVOLTocR.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "A";
                        TampsanpcurrLowVOLTocR.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = dt.Rows[rowcnt][9].ToString();
                        TampsanpcurrLowVOLTocR.Attributes.Append(attributeprkwh1);
                        tamprtcLowVOLToc.AppendChild(TampsanpcurrLowVOLTocR);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P7-1-18-0-0";
                        TampsanpkwhLowVOLToc.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "k";
                        TampsanpkwhLowVOLToc.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = dt.Rows[rowcnt][3].ToString();
                        TampsanpkwhLowVOLToc.Attributes.Append(attributeprkwh1);
                        tamprtcLowVOLToc.AppendChild(TampsanpkwhLowVOLToc);
                    }
                    if (dt.Rows[rowcnt][0].ToString() == "Low Voltage" && dt.Rows[rowcnt][1].ToString() == "Restoration")
                    {
                        attributert = xml_doc.CreateAttribute("CODE");
                        attributert.Value = dt.Rows[rowcnt][6].ToString();
                        tamprtcLowVOLTre.Attributes.Append(attributert);
                        attributeprkwh1 = xml_doc.CreateAttribute("STATUS");
                        attributeprkwh1.Value = "1";
                        tamprtcLowVOLTre.Attributes.Append(attributeprkwh1);
                        attribute1rt = xml_doc.CreateAttribute("TIME");
                        attribute1rt.Value = dt.Rows[rowcnt][2].ToString();
                        tamprtcLowVOLTre.Attributes.Append(attribute1rt);
                        tampevent.AppendChild(tamprtcLowVOLTre);

                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P1-2-1-1-0";
                        TampsanpvolLowVOLTre.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "V";
                        TampsanpvolLowVOLTre.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = dt.Rows[rowcnt][4].ToString();
                        TampsanpvolLowVOLTre.Attributes.Append(attributeprkwh1);
                        tamprtcLowVOLTre.AppendChild(TampsanpvolLowVOLTre);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P1-2-2-1-0";
                        TampsanpvolLowVOLTreR.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "Vr";
                        TampsanpvolLowVOLTreR.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = dt.Rows[rowcnt][8].ToString();
                        TampsanpvolLowVOLTreR.Attributes.Append(attributeprkwh1);
                        tamprtcLowVOLTre.AppendChild(TampsanpvolLowVOLTreR);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P2-2-1-1-0";
                        TampsanpcurrLowVOLTre.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "A";
                        TampsanpcurrLowVOLTre.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = dt.Rows[rowcnt][5].ToString();
                        TampsanpcurrLowVOLTre.Attributes.Append(attributeprkwh1);
                        tamprtcLowVOLTre.AppendChild(TampsanpcurrLowVOLTre);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P2-2-2-1-0";
                        TampsanpcurrLowVOLTreR.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "A";
                        TampsanpcurrLowVOLTreR.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = dt.Rows[rowcnt][9].ToString();
                        TampsanpcurrLowVOLTreR.Attributes.Append(attributeprkwh1);
                        tamprtcLowVOLTre.AppendChild(TampsanpcurrLowVOLTreR);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P7-1-18-0-0";
                        TampsanpkwhLowVOLTre.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "k";
                        TampsanpkwhLowVOLTre.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = dt.Rows[rowcnt][3].ToString();
                        TampsanpkwhLowVOLTre.Attributes.Append(attributeprkwh1);
                        tamprtcLowVOLTre.AppendChild(TampsanpkwhLowVOLTre);
                    }
                    if (dt.Rows[rowcnt][0].ToString() == "Voltage unbalance" && dt.Rows[rowcnt][1].ToString() == "Occurrence")
                    {
                        attributert = xml_doc.CreateAttribute("CODE");
                        attributert.Value = dt.Rows[rowcnt][6].ToString();
                        tamprtcVOLUNBALoc.Attributes.Append(attributert);
                        attributeprkwh1 = xml_doc.CreateAttribute("STATUS");
                        attributeprkwh1.Value = "0";
                        tamprtcVOLUNBALoc.Attributes.Append(attributeprkwh1);
                        attribute1rt = xml_doc.CreateAttribute("TIME");
                        attribute1rt.Value = dt.Rows[rowcnt][2].ToString();
                        tamprtcVOLUNBALoc.Attributes.Append(attribute1rt);
                        tampevent.AppendChild(tamprtcVOLUNBALoc);

                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P1-2-1-1-0";
                        TampsanpvolVOLUNBALoc.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "V";
                        TampsanpvolVOLUNBALoc.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = dt.Rows[rowcnt][4].ToString();
                        TampsanpvolVOLUNBALoc.Attributes.Append(attributeprkwh1);
                        tamprtcVOLUNBALoc.AppendChild(TampsanpvolVOLUNBALoc);
                        //

                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P1-2-2-1-0";
                        TampsanpvolVOLUNBALocR.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "Vr";
                        TampsanpvolVOLUNBALocR.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = dt.Rows[rowcnt][8].ToString();
                        TampsanpvolVOLUNBALocR.Attributes.Append(attributeprkwh1);
                        tamprtcVOLUNBALoc.AppendChild(TampsanpvolVOLUNBALocR);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P2-2-1-1-0";
                        TampsanpcurrVOLUNBALoc.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "A";
                        TampsanpcurrVOLUNBALoc.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = dt.Rows[rowcnt][5].ToString();
                        TampsanpcurrVOLUNBALoc.Attributes.Append(attributeprkwh1);
                        tamprtcVOLUNBALoc.AppendChild(TampsanpcurrVOLUNBALoc);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P2-2-2-1-0";
                        TampsanpcurrVOLUNBALocR.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "A";
                        TampsanpcurrVOLUNBALocR.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = dt.Rows[rowcnt][9].ToString();
                        TampsanpcurrVOLUNBALocR.Attributes.Append(attributeprkwh1);
                        tamprtcVOLUNBALoc.AppendChild(TampsanpcurrVOLUNBALocR);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P7-1-18-0-0";
                        TampsanpkwhVOLUNBALoc.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "k";
                        TampsanpkwhVOLUNBALoc.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = dt.Rows[rowcnt][3].ToString();
                        TampsanpkwhVOLUNBALoc.Attributes.Append(attributeprkwh1);
                        tamprtcVOLUNBALoc.AppendChild(TampsanpkwhVOLUNBALoc);
                    }
                    if (dt.Rows[rowcnt][0].ToString() == "Voltage unbalance" && dt.Rows[rowcnt][1].ToString() == "Restoration")
                    {
                        attributert = xml_doc.CreateAttribute("CODE");
                        attributert.Value = dt.Rows[rowcnt][6].ToString();
                        tamprtcVOLUNBALre.Attributes.Append(attributert);
                        attributeprkwh1 = xml_doc.CreateAttribute("STATUS");
                        attributeprkwh1.Value = "1";
                        tamprtcVOLUNBALre.Attributes.Append(attributeprkwh1);
                        attribute1rt = xml_doc.CreateAttribute("TIME");
                        attribute1rt.Value = dt.Rows[rowcnt][2].ToString();
                        tamprtcVOLUNBALre.Attributes.Append(attribute1rt);
                        tampevent.AppendChild(tamprtcVOLUNBALre);

                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P1-2-1-1-0";
                        TampsanpvolVOLUNBALre.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "V";
                        TampsanpvolVOLUNBALre.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = dt.Rows[rowcnt][4].ToString();
                        TampsanpvolVOLUNBALre.Attributes.Append(attributeprkwh1);
                        tamprtcVOLUNBALre.AppendChild(TampsanpvolVOLUNBALre);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P1-2-2-1-0";
                        TampsanpvolVOLUNBALreR.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "Vr";
                        TampsanpvolVOLUNBALreR.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = dt.Rows[rowcnt][8].ToString();
                        TampsanpvolVOLUNBALreR.Attributes.Append(attributeprkwh1);
                        tamprtcVOLUNBALre.AppendChild(TampsanpvolVOLUNBALreR);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P2-2-1-1-0";
                        TampsanpcurrVOLUNBALre.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "A";
                        TampsanpcurrVOLUNBALre.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = dt.Rows[rowcnt][5].ToString();
                        TampsanpcurrVOLUNBALre.Attributes.Append(attributeprkwh1);
                        tamprtcVOLUNBALre.AppendChild(TampsanpcurrVOLUNBALre);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P2-2-2-1-0";
                        TampsanpcurrVOLUNBALreR.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "A";
                        TampsanpcurrVOLUNBALreR.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = dt.Rows[rowcnt][9].ToString();
                        TampsanpcurrVOLUNBALreR.Attributes.Append(attributeprkwh1);
                        tamprtcVOLUNBALre.AppendChild(TampsanpcurrVOLUNBALreR);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P7-1-18-0-0";
                        TampsanpkwhVOLUNBALre.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "k";
                        TampsanpkwhVOLUNBALre.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = dt.Rows[rowcnt][3].ToString();
                        TampsanpkwhVOLUNBALre.Attributes.Append(attributeprkwh1);
                        tamprtcVOLUNBALre.AppendChild(TampsanpkwhVOLUNBALre);
                    }
                    if (dt.Rows[rowcnt][0].ToString() == "Current Unbalance" && dt.Rows[rowcnt][1].ToString() == "Occurrence")
                    {
                        attributert = xml_doc.CreateAttribute("CODE");
                        attributert.Value = dt.Rows[rowcnt][6].ToString();
                        tamprtcCURRUNBALoc.Attributes.Append(attributert);
                        attributeprkwh1 = xml_doc.CreateAttribute("STATUS");
                        attributeprkwh1.Value = "0";
                        tamprtcCURRUNBALoc.Attributes.Append(attributeprkwh1);
                        attribute1rt = xml_doc.CreateAttribute("TIME");
                        attribute1rt.Value = dt.Rows[rowcnt][2].ToString();
                        tamprtcCURRUNBALoc.Attributes.Append(attribute1rt);
                        tampevent.AppendChild(tamprtcCURRUNBALoc);

                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P1-2-1-1-0";
                        TampsanpvolCURRUNBALoc.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "V";
                        TampsanpvolCURRUNBALoc.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");

                        attributeprkwh1.Value = dt.Rows[rowcnt][4].ToString();
                        TampsanpvolCURRUNBALoc.Attributes.Append(attributeprkwh1);
                        tamprtcCURRUNBALoc.AppendChild(TampsanpvolCURRUNBALoc);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P1-2-2-1-0";
                        TampsanpvolCURRUNBALocR.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "Vr";
                        TampsanpvolCURRUNBALocR.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");

                        attributeprkwh1.Value = dt.Rows[rowcnt][8].ToString();
                        TampsanpvolCURRUNBALocR.Attributes.Append(attributeprkwh1);
                        tamprtcCURRUNBALoc.AppendChild(TampsanpvolCURRUNBALocR);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P2-2-1-1-0";
                        TampsanpcurrCURRUNBALoc.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "A";
                        TampsanpcurrCURRUNBALoc.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = dt.Rows[rowcnt][5].ToString();
                        TampsanpcurrCURRUNBALoc.Attributes.Append(attributeprkwh1);
                        tamprtcCURRUNBALoc.AppendChild(TampsanpcurrCURRUNBALoc);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P2-2-2-1-0";
                        TampsanpcurrCURRUNBALocR.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "A";
                        TampsanpcurrCURRUNBALocR.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = dt.Rows[rowcnt][9].ToString();
                        TampsanpcurrCURRUNBALocR.Attributes.Append(attributeprkwh1);
                        tamprtcCURRUNBALoc.AppendChild(TampsanpcurrCURRUNBALocR);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P7-1-18-0-0";
                        TampsanpkwhCURRUNBALoc.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "k";
                        TampsanpkwhCURRUNBALoc.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = dt.Rows[rowcnt][3].ToString();
                        TampsanpkwhCURRUNBALoc.Attributes.Append(attributeprkwh1);
                        tamprtcCURRUNBALoc.AppendChild(TampsanpkwhCURRUNBALoc);
                    }
                    if (dt.Rows[rowcnt][0].ToString() == "Current Unbalance" && dt.Rows[rowcnt][1].ToString() == "Restoration")
                    {
                        attributert = xml_doc.CreateAttribute("CODE");
                        attributert.Value = dt.Rows[rowcnt][6].ToString();
                        tamprtcCURRUNBALre.Attributes.Append(attributert);
                        attributeprkwh1 = xml_doc.CreateAttribute("STATUS");
                        attributeprkwh1.Value = "1";
                        tamprtcCURRUNBALre.Attributes.Append(attributeprkwh1);
                        attribute1rt = xml_doc.CreateAttribute("TIME");
                        attribute1rt.Value = dt.Rows[rowcnt][2].ToString();
                        tamprtcCURRUNBALre.Attributes.Append(attribute1rt);
                        tampevent.AppendChild(tamprtcCURRUNBALre);

                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P1-2-1-1-0";
                        TampsanpvolCURRUNBALre.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "V";
                        TampsanpvolCURRUNBALre.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = dt.Rows[rowcnt][4].ToString();
                        TampsanpvolCURRUNBALre.Attributes.Append(attributeprkwh1);
                        tamprtcCURRUNBALre.AppendChild(TampsanpvolCURRUNBALre);
                        //

                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P1-2-2-1-0";
                        TampsanpvolCURRUNBALreR.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "Vr";
                        TampsanpvolCURRUNBALreR.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = dt.Rows[rowcnt][8].ToString();
                        TampsanpvolCURRUNBALreR.Attributes.Append(attributeprkwh1);
                        tamprtcCURRUNBALre.AppendChild(TampsanpvolCURRUNBALreR);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P2-2-1-1-0";
                        TampsanpcurrCURRUNBALre.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "A";
                        TampsanpcurrCURRUNBALre.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = dt.Rows[rowcnt][5].ToString();
                        TampsanpcurrCURRUNBALre.Attributes.Append(attributeprkwh1);
                        tamprtcCURRUNBALre.AppendChild(TampsanpcurrCURRUNBALre);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P2-2-2-1-0";
                        TampsanpcurrCURRUNBALreR.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "A";
                        TampsanpcurrCURRUNBALreR.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = dt.Rows[rowcnt][9].ToString();
                        TampsanpcurrCURRUNBALreR.Attributes.Append(attributeprkwh1);
                        tamprtcCURRUNBALre.AppendChild(TampsanpcurrCURRUNBALreR);
                        //
                        attributeprkwh2 = xml_doc.CreateAttribute("PARAMCODE");
                        attributeprkwh2.Value = "P7-1-18-0-0";
                        TampsanpkwhCURRUNBALre.Attributes.Append(attributeprkwh2);
                        attributeprkwh = xml_doc.CreateAttribute("UNIT");
                        attributeprkwh.Value = "k";
                        TampsanpkwhCURRUNBALre.Attributes.Append(attributeprkwh);
                        attributeprkwh1 = xml_doc.CreateAttribute("VALUE");
                        attributeprkwh1.Value = dt.Rows[rowcnt][3].ToString();
                        TampsanpkwhCURRUNBALre.Attributes.Append(attributeprkwh1);
                        tamprtcCURRUNBALre.AppendChild(TampsanpkwhCURRUNBALre);
                    }
                    //  tampevent.AppendChild(tamprtc);
                    //   tampevent.AppendChild(tampevent);
                    //  ind++;
                    rowcnt++;
                    //    }
                }
                //   Meter.AppendChild(Tempkwh_prsnt);
                //  Meter31.AppendChild(prsntrtc);
                Meter.AppendChild(Meter31);

                Meter.AppendChild(tampevent);
                //   Meter.AppendChild(TempkWh_H1);
                //   Meter.AppendChild(TempkWh_H2);
                //   Meter.AppendChild(TempkWh_H3);
                //  Meter.AppendChild(TempkWh_H4);
                //  Meter.AppendChild(TempkWh_H5);
                //   Meter.AppendChild(TempkWh_H6);
                // Meter.AppendChild(Tempmd_prsnt);
                //Meter.AppendChild(Tempmd_H1);
                //Meter.AppendChild(Tempmd_H2);
                //Meter.AppendChild(Tempmd_H3);
                //Meter.AppendChild(Tempmd_H4);
                //Meter.AppendChild(Tempmd_H5);
                //Meter.AppendChild(Tempmd_H6);

                //Meter.AppendChild(Tempevent_type);
                //Meter.AppendChild(Tempneu_occur);
                //Meter.AppendChild(Tempneu_restore);
                //Meter.AppendChild(Temprev_occur);
                //Meter.AppendChild(Temprev_restore);
                //Meter.AppendChild(Tempearth_occur);
                //Meter.AppendChild(Tempearth_restore);
                Meter.AppendChild(Tempreading_dttime);
                Meter.AppendChild(Tempreporting_dttime);
                //  XmlElement root1 = xml_doc.CreateElement("D3");
                //  root.AppendChild(root1);

            }
        }
    }
}

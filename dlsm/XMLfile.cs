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
    class XMLfile
    {
        OleDbConnection con;
       // string ConnectionString = "Provider=Microsoft.Jet.OLEDB.4.0;Data Source=C:\\mpvvkl\\AEWBCS\\DcdDBase.mdb;Jet OLEDB:Database Password=aewsiddhant";
        string ConnectionString = ConfigurationManager.ConnectionStrings["ConnectionString"].ConnectionString;
       // string BCSConnectionString = ConfigurationManager.AppSettings["ConnectionString"];
        string[] mtrno = new string[0];
        string[] RTC = new string[0];
        string[] InstantaneousLoad = new string[0];
        string[] InstantaneousPowerFactor = new string[0];
        string[] InstantaneousCurrent = new string[0];
        string[] InstantaneousVoltage = new string[0];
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
        #region
        public void createstring()
        {
            OleDbConnection c = new OleDbConnection(ConfigurationManager.AppSettings["ConnectionString"]);
            c.Open();
            //  string SQL = "SELECT MeterSerialNo, PcDownloadingDate, Index FROM InstantaneousQty";
            string SQL = "SELECT MeterSerialNo,RTC,PcDwnldTime,MriId,MriRtc,Indx FROM GeneralTbl";
            OleDbDataAdapter da = new OleDbDataAdapter(SQL, c);
            DataTable dt = new DataTable();
            da.Fill(dt);
            string SQL2 = "SELECT Para5,Para4,Para2,Para1,Indx FROM Instant";
            OleDbDataAdapter da2 = new OleDbDataAdapter(SQL2, c);
            DataTable dt2 = new DataTable();
            da2.Fill(dt2);
            Array.Resize(ref mtrno, dt.Rows.Count);
            Array.Resize(ref RTC, dt.Rows.Count);
            Array.Resize(ref mtrno, dt.Rows.Count);

            Array.Resize(ref InstantaneousLoad, dt2.Rows.Count);
            Array.Resize(ref InstantaneousPowerFactor, dt2.Rows.Count);
            Array.Resize(ref InstantaneousCurrent, dt2.Rows.Count);
            Array.Resize(ref InstantaneousVoltage, dt2.Rows.Count);
            Array.Resize(ref PcDownloadingDate, dt.Rows.Count);
            Array.Resize(ref MRIID, dt.Rows.Count);
            Array.Resize(ref MRIRTC, dt.Rows.Count);
            Array.Resize(ref reading_dttime, dt.Rows.Count);
            Array.Resize(ref index, dt.Rows.Count);
          //  Array.Resize(ref batch, dt.Rows.Count);
            Array.Resize(ref kwh, 7 * dt.Rows.Count);
            Array.Resize(ref md, 7 * dt.Rows.Count);
            //Array.Resize(ref phone_no, dt.Rows.Count);
            Array.Resize(ref mtr_serial_no, dt.Rows.Count);

            for (int i = 0; i < dt2.Rows.Count; i++)
            {
                InstantaneousLoad[i] = dt2.Rows[i][0].ToString();
                InstantaneousPowerFactor[i] = dt2.Rows[i][1].ToString();
                InstantaneousCurrent[i] = dt2.Rows[i][2].ToString();
                InstantaneousVoltage[i] = dt2.Rows[i][3].ToString();
            }
            for (int i = 0; i < dt.Rows.Count; i++)
            {
                mtrno[i] = dt.Rows[i][0].ToString();
                RTC[i] = dt.Rows[i][1].ToString();
               
                PcDownloadingDate[i] = dt.Rows[i][2].ToString();
                MRIID[i] = dt.Rows[i][3].ToString();
                MRIRTC[i] = dt.Rows[i][4].ToString();
                index[i] = dt.Rows[i][5].ToString();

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
            }
           string f ="Present";
            for (int j = 0; j < index.Length; j++)
            {
                SQL = "SELECT [Para1] FROM Billing WHERE Indx = " + index[j] + "";
                SQL = SQL + " and History = '"+f+"'";
                da = new OleDbDataAdapter(SQL, c);
                dt = new DataTable();
                da.Fill(dt);
                dt.NewRow();
                for (int r = 1; r <= 6; r++)
                {
                    SQL = "select [Para1] from Billing where [Indx] = " + index[j] + "";
                    SQL = SQL + " and [History] = 'H" + r + "'";
                    da = new OleDbDataAdapter(SQL, c);
                    //dt = new DataTable();
                    da.Fill(dt);
                }
               // for (int i = 0; i < dt.Columns.Count; i++)
                    kwh[j * 7 + 0] = dt.Rows[0][0].ToString();

                //SQL = "SELECT [KVAMD(Present)], [KVAMD(1mon)], [KVAMD(2mon)], [KVAMD(3mon)], [KVAMD(4mon)], [KVAMD(5mon)], [KVAMD(6mon)] FROM KVAMD WHERE Index = " + index[j] + ";";
                //da = new OleDbDataAdapter(SQL, con);
                //dt = new DataTable();
                //da.Fill(dt);
                SQL = "SELECT [Para2],[Para3] FROM Billing WHERE Indx = " + index[j] + ";";
                da = new OleDbDataAdapter(SQL, c);
                SQL = SQL + " and [History] = '" + f + "'";
                dt = new DataTable();
                da.Fill(dt);
                dt.NewRow();
                for (int r = 1; r <= 6; r++)
                {
                    SQL = "select [Para2],[Para3] from Billing where [Indx] = " + index[j] + "";
                    SQL = SQL + " and [History] = 'H" + r + "'";
                    da = new OleDbDataAdapter(SQL, c);
                    //dt = new DataTable();
                    da.Fill(dt);
                }
              // for (int i = 0; i < dt.Columns.Count; i++)
                md[j * 7 + 0] = dt.Rows[0][0].ToString() + dt.Rows[0][1].ToString();

                //SQL = "SELECT [Date_time] FROM Temper_status WHERE Index = " + index[j] + " AND [Event Type] = 'Reverse' AND [Event_Staus] = 'Occurence';";
                //da = new OleDbDataAdapter(SQL, c);
                //dt = new DataTable();
                //da.Fill(dt);
                //if (dt.Rows.Count != 0)
                //{
                //    Array.Resize(ref rev_occur, rev_occur.Length + 1);
                //    rev_occur[rev_occur.Length - 1] = dt.Rows[dt.Rows.Count - 1][0].ToString();
                //}


                //SQL = "SELECT [Date_time] FROM Temper_status WHERE Index = " + index[j] + " AND [Event Type] = 'Reverse' AND [Event_Staus] = 'Restore';";
                //da = new OleDbDataAdapter(SQL, c);
                //dt = new DataTable();
                //da.Fill(dt);
                //if (dt.Rows.Count != 0)
                //{
                //    Array.Resize(ref rev_restore, rev_restore.Length + 1);
                //    rev_restore[rev_restore.Length - 1] = dt.Rows[dt.Rows.Count - 1][0].ToString();
                //}

                //SQL = "SELECT [Date_time] FROM Temper_status WHERE Index = " + index[j] + " AND [Event Type] = 'Earth' AND [Event_Staus] = 'Occurence';";
                //da = new OleDbDataAdapter(SQL, c);
                //dt = new DataTable();
                //da.Fill(dt);
                //if (dt.Rows.Count != 0)
                //{
                //    Array.Resize(ref earth_occur, earth_occur.Length + 1);
                //    earth_occur[earth_occur.Length - 1] = dt.Rows[dt.Rows.Count - 1][0].ToString();
                //}

                //SQL = "SELECT [Date_time] FROM Temper_status WHERE Index = " + index[j] + " AND [Event Type] = 'Earth' AND [Event_Staus] = 'Restore';";
                //da = new OleDbDataAdapter(SQL, c);
                //dt = new DataTable();
                //da.Fill(dt);
                //if (dt.Rows.Count != 0)
                //{
                //    Array.Resize(ref earth_restore, earth_restore.Length + 1);
                //    earth_restore[earth_restore.Length - 1] = dt.Rows[dt.Rows.Count - 1][0].ToString();
                //}

                //SQL = "SELECT [Date_time] FROM Temper_status WHERE Index = " + index[j] + " AND [Event Type] = 'Neu Missing' AND [Event_Staus] = 'Occurence';";
                //da = new OleDbDataAdapter(SQL, con);
                //dt = new DataTable();
                //da.Fill(dt);
                //if (dt.Rows.Count != 0)
                //{
                //    Array.Resize(ref neu_occur, neu_occur.Length + 1);
                //    neu_occur[neu_occur.Length - 1] = dt.Rows[dt.Rows.Count - 1][0].ToString();
                //}

                //SQL = "SELECT [Date_time] FROM Temper_status WHERE Index = " + index[j] + " AND [Event Type] = 'Neu Missing' AND [Event_Staus] = 'Restore';";
                //da = new OleDbDataAdapter(SQL, con);
                //dt = new DataTable();
                //da.Fill(dt);
                //if (dt.Rows.Count != 0)
                //{
                //    Array.Resize(ref neu_restore, neu_restore.Length + 1);
                //    neu_restore[neu_restore.Length - 1] = dt.Rows[dt.Rows.Count - 1][0].ToString();
                //}

                //SQL = "SELECT [Event Type] FROM Temper_status WHERE Index = " + index[j] + ";";
                //da = new OleDbDataAdapter(SQL, con);
                //dt = new DataTable();
                //da.Fill(dt);
                //string e_type = "";
                //for (int i = 0; i < dt.Rows.Count; i++)
                //{
                //    if (dt.Rows[i][0].ToString() != "")
                //        e_type = dt.Rows[i][0].ToString();
                //}
                //Array.Resize(ref event_type, event_type.Length + 1);
                //event_type[event_type.Length - 1] = e_type;
            }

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




        string PATH = @"C:\DCDMontelBcs\\BCSXMLfile\\" + DateTime.Now.ToString("dd-MM-yy HH-mm-ss") + ".xml";
        public void createXML()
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
            for (int j = 0; j < mtrno.Length; j++)
            {

                //Create neccessary nodes

               // XmlElement Meter2 = xml_doc.CreateElement("D3");
                XmlElement Meter = xml_doc.CreateElement("Meter");
                XmlComment coment = xml_doc.CreateComment((j + 1).ToString() + " Meter Data");
                XmlElement Tempmtrno = xml_doc.CreateElement("Mtrno");
                XmlElement TempmtrRTC = xml_doc.CreateElement("MtrRTC");
                XmlElement TInstantaneousLoad = xml_doc.CreateElement("InstantaneousLoad");
                XmlElement TInstantaneousPowerFactor = xml_doc.CreateElement("InstantaneousPowerFactor");
                XmlElement TInstantaneousCurrent = xml_doc.CreateElement("InstantaneousCurrent");
                XmlElement TInstantaneousVoltage = xml_doc.CreateElement("InstantaneousVoltage");
                XmlElement TPcDownloadingDate = xml_doc.CreateElement("PcDownloadingDate");
                XmlElement TMRIID = xml_doc.CreateElement("MRIID");
                XmlElement TMRIRTC = xml_doc.CreateElement("MRIRTC");

                XmlElement Tempkwh_prsnt = xml_doc.CreateElement("KWH_Present");
                XmlElement TempkWh_H1 = xml_doc.CreateElement("kWh_H2");
                XmlElement TempkWh_H2 = xml_doc.CreateElement("kWh_H2");
                XmlElement TempkWh_H3 = xml_doc.CreateElement("kWh_H3");
                XmlElement TempkWh_H4 = xml_doc.CreateElement("kWh_H4");
                XmlElement TempkWh_H5 = xml_doc.CreateElement("kWh_H5");
                XmlElement TempkWh_H6 = xml_doc.CreateElement("kWh_H6");
                XmlElement Tempmd_prsnt = xml_doc.CreateElement("MD_Present");
                XmlElement Tempmd_H1 = xml_doc.CreateElement("MD_H1");
                XmlElement Tempmd_H2 = xml_doc.CreateElement("MD_H2");
                XmlElement Tempmd_H3 = xml_doc.CreateElement("MD_H3");
                XmlElement Tempmd_H4 = xml_doc.CreateElement("MD_H4");
                XmlElement Tempmd_H5 = xml_doc.CreateElement("MD_H5");
                XmlElement Tempmd_H6 = xml_doc.CreateElement("MD_H6");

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


                TInstantaneousLoad.InnerText = InstantaneousLoad[j];
                TInstantaneousPowerFactor.InnerText = InstantaneousPowerFactor[j];
                TInstantaneousCurrent.InnerText = InstantaneousCurrent[j];
                TInstantaneousVoltage.InnerText = InstantaneousVoltage[j];
                TPcDownloadingDate.InnerText = PcDownloadingDate[j];
                TMRIID.InnerText = MRIID[j];
                TMRIRTC.InnerText = MRIRTC[j];
                //Tempkwh.InnerText = "";                    
                Tempkwh_prsnt.InnerText = kwh[i];
                TempkWh_H1.InnerText = kwh[i + 1];
                TempkWh_H2.InnerText = kwh[i + 2];
                TempkWh_H3.InnerText = kwh[i + 3];
                TempkWh_H4.InnerText = kwh[i + 4];
                TempkWh_H5.InnerText = kwh[i + 5];
                TempkWh_H6.InnerText = kwh[i + 6];

                //Tempmd.InnerText = "";
                Tempmd_prsnt.InnerText = md[i];
                Tempmd_H1.InnerText = md[i + 1];
                Tempmd_H2.InnerText = md[i + 2];
                Tempmd_H3.InnerText = md[i + 3];
                Tempmd_H4.InnerText = md[i + 4];
                Tempmd_H5.InnerText = md[i + 5];
                Tempmd_H6.InnerText = md[i + 6];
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
                Meter.AppendChild(coment);
                Meter.AppendChild(Tempmtrno);
                Meter.AppendChild(TempmtrRTC);
                Meter.AppendChild(TInstantaneousLoad);
                Meter.AppendChild(TInstantaneousPowerFactor);
                Meter.AppendChild(TInstantaneousCurrent);
                Meter.AppendChild(TInstantaneousVoltage);
                Meter.AppendChild(TPcDownloadingDate);
                Meter.AppendChild(TMRIID);
                Meter.AppendChild(TMRIRTC);

                Meter.AppendChild(Tempkwh_prsnt);
                Meter.AppendChild(TempkWh_H1);
                Meter.AppendChild(TempkWh_H2);
                Meter.AppendChild(TempkWh_H3);
                Meter.AppendChild(TempkWh_H4);
                Meter.AppendChild(TempkWh_H5);
                Meter.AppendChild(TempkWh_H6);
                Meter.AppendChild(Tempmd_prsnt);
                Meter.AppendChild(Tempmd_H1);
                Meter.AppendChild(Tempmd_H2);
                Meter.AppendChild(Tempmd_H3);
                Meter.AppendChild(Tempmd_H4);
                Meter.AppendChild(Tempmd_H5);
                Meter.AppendChild(Tempmd_H6);

                Meter.AppendChild(Tempevent_type);
                Meter.AppendChild(Tempneu_occur);
                Meter.AppendChild(Tempneu_restore);
                Meter.AppendChild(Temprev_occur);
                Meter.AppendChild(Temprev_restore);
                Meter.AppendChild(Tempearth_occur);
                Meter.AppendChild(Tempearth_restore);
                Meter.AppendChild(Tempreading_dttime);
                Meter.AppendChild(Tempreporting_dttime);
                XmlElement root1 = xml_doc.CreateElement("D3");
                root.AppendChild(root1);

            }
            xml_doc.AppendChild(declaration);
            xml_doc.AppendChild(comment);
            xml_doc.AppendChild(root);
            xml_doc.Save(PATH);
            MessageBox.Show("xml file create successfully");
        }
    }
}

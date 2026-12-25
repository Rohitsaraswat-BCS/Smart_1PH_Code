using Newtonsoft.Json;
using Org.BouncyCastle.Crypto.Engines;
using Org.BouncyCastle.Crypto.Modes;
using Org.BouncyCastle.Crypto.Parameters;
using System;
using System.Collections.Generic;
using System.Data.SqlClient;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Net;
using System.Net.Sockets;
using System.Text;
using System.Windows.Forms;
using static System.Windows.Forms.AxHost;
using static System.Windows.Forms.VisualStyles.VisualStyleElement.Rebar;


namespace dlsm
{
    public partial class HES_CONFIGURATION : Form
    {
        public HES_CONFIGURATION()
        {
            InitializeComponent();
        }
        byte[] sbox = new byte[]
        {
          //0     1    2      3     4    5     6     7      8    9     A      B    C     D     E     F
          0x63, 0x7c, 0x77, 0x7b, 0xf2, 0x6b, 0x6f, 0xc5, 0x30, 0x01, 0x67, 0x2b, 0xfe, 0xd7, 0xab, 0x76,
          0xca, 0x82, 0xc9, 0x7d, 0xfa, 0x59, 0x47, 0xf0, 0xad, 0xd4, 0xa2, 0xaf, 0x9c, 0xa4, 0x72, 0xc0,
          0xb7, 0xfd, 0x93, 0x26, 0x36, 0x3f, 0xf7, 0xcc, 0x34, 0xa5, 0xe5, 0xf1, 0x71, 0xd8, 0x31, 0x15,
          0x04, 0xc7, 0x23, 0xc3, 0x18, 0x96, 0x05, 0x9a, 0x07, 0x12, 0x80, 0xe2, 0xeb, 0x27, 0xb2, 0x75,
          0x09, 0x83, 0x2c, 0x1a, 0x1b, 0x6e, 0x5a, 0xa0, 0x52, 0x3b, 0xd6, 0xb3, 0x29, 0xe3, 0x2f, 0x84,
          0x53, 0xd1, 0x00, 0xed, 0x20, 0xfc, 0xb1, 0x5b, 0x6a, 0xcb, 0xbe, 0x39, 0x4a, 0x4c, 0x58, 0xcf,
          0xd0, 0xef, 0xaa, 0xfb, 0x43, 0x4d, 0x33, 0x85, 0x45, 0xf9, 0x02, 0x7f, 0x50, 0x3c, 0x9f, 0xa8,
          0x51, 0xa3, 0x40, 0x8f, 0x92, 0x9d, 0x38, 0xf5, 0xbc, 0xb6, 0xda, 0x21, 0x10, 0xff, 0xf3, 0xd2,
          0xcd, 0x0c, 0x13, 0xec, 0x5f, 0x97, 0x44, 0x17, 0xc4, 0xa7, 0x7e, 0x3d, 0x64, 0x5d, 0x19, 0x73,
          0x60, 0x81, 0x4f, 0xdc, 0x22, 0x2a, 0x90, 0x88, 0x46, 0xee, 0xb8, 0x14, 0xde, 0x5e, 0x0b, 0xdb,
          0xe0, 0x32, 0x3a, 0x0a, 0x49, 0x06, 0x24, 0x5c, 0xc2, 0xd3, 0xac, 0x62, 0x91, 0x95, 0xe4, 0x79,
          0xe7, 0xc8, 0x37, 0x6d, 0x8d, 0xd5, 0x4e, 0xa9, 0x6c, 0x56, 0xf4, 0xea, 0x65, 0x7a, 0xae, 0x08,
          0xba, 0x78, 0x25, 0x2e, 0x1c, 0xa6, 0xb4, 0xc6, 0xe8, 0xdd, 0x74, 0x1f, 0x4b, 0xbd, 0x8b, 0x8a,
          0x70, 0x3e, 0xb5, 0x66, 0x48, 0x03, 0xf6, 0x0e, 0x61, 0x35, 0x57, 0xb9, 0x86, 0xc1, 0x1d, 0x9e,
          0xe1, 0xf8, 0x98, 0x11, 0x69, 0xd9, 0x8e, 0x94, 0x9b, 0x1e, 0x87, 0xe9, 0xce, 0x55, 0x28, 0xdf,
          0x8c, 0xa1, 0x89, 0x0d, 0xbf, 0xe6, 0x42, 0x68, 0x41, 0x99, 0x2d, 0x0f, 0xb0, 0x54, 0xbb, 0x16
        };
        byte[] rsbox = new byte[]
        {
          0x52, 0x09, 0x6a, 0xd5, 0x30, 0x36, 0xa5, 0x38, 0xbf, 0x40, 0xa3, 0x9e, 0x81, 0xf3, 0xd7, 0xfb,
          0x7c, 0xe3, 0x39, 0x82, 0x9b, 0x2f, 0xff, 0x87, 0x34, 0x8e, 0x43, 0x44, 0xc4, 0xde, 0xe9, 0xcb,
          0x54, 0x7b, 0x94, 0x32, 0xa6, 0xc2, 0x23, 0x3d, 0xee, 0x4c, 0x95, 0x0b, 0x42, 0xfa, 0xc3, 0x4e,
          0x08, 0x2e, 0xa1, 0x66, 0x28, 0xd9, 0x24, 0xb2, 0x76, 0x5b, 0xa2, 0x49, 0x6d, 0x8b, 0xd1, 0x25,
          0x72, 0xf8, 0xf6, 0x64, 0x86, 0x68, 0x98, 0x16, 0xd4, 0xa4, 0x5c, 0xcc, 0x5d, 0x65, 0xb6, 0x92,
          0x6c, 0x70, 0x48, 0x50, 0xfd, 0xed, 0xb9, 0xda, 0x5e, 0x15, 0x46, 0x57, 0xa7, 0x8d, 0x9d, 0x84,
          0x90, 0xd8, 0xab, 0x00, 0x8c, 0xbc, 0xd3, 0x0a, 0xf7, 0xe4, 0x58, 0x05, 0xb8, 0xb3, 0x45, 0x06,
          0xd0, 0x2c, 0x1e, 0x8f, 0xca, 0x3f, 0x0f, 0x02, 0xc1, 0xaf, 0xbd, 0x03, 0x01, 0x13, 0x8a, 0x6b,
          0x3a, 0x91, 0x11, 0x41, 0x4f, 0x67, 0xdc, 0xea, 0x97, 0xf2, 0xcf, 0xce, 0xf0, 0xb4, 0xe6, 0x73,
          0x96, 0xac, 0x74, 0x22, 0xe7, 0xad, 0x35, 0x85, 0xe2, 0xf9, 0x37, 0xe8, 0x1c, 0x75, 0xdf, 0x6e,
          0x47, 0xf1, 0x1a, 0x71, 0x1d, 0x29, 0xc5, 0x89, 0x6f, 0xb7, 0x62, 0x0e, 0xaa, 0x18, 0xbe, 0x1b,
          0xfc, 0x56, 0x3e, 0x4b, 0xc6, 0xd2, 0x79, 0x20, 0x9a, 0xdb, 0xc0, 0xfe, 0x78, 0xcd, 0x5a, 0xf4,
          0x1f, 0xdd, 0xa8, 0x33, 0x88, 0x07, 0xc7, 0x31, 0xb1, 0x12, 0x10, 0x59, 0x27, 0x80, 0xec, 0x5f,
          0x60, 0x51, 0x7f, 0xa9, 0x19, 0xb5, 0x4a, 0x0d, 0x2d, 0xe5, 0x7a, 0x9f, 0x93, 0xc9, 0x9c, 0xef,
          0xa0, 0xe0, 0x3b, 0x4d, 0xae, 0x2a, 0xf5, 0xb0, 0xc8, 0xeb, 0xbb, 0x3c, 0x83, 0x53, 0x99, 0x61,
          0x17, 0x2b, 0x04, 0x7e, 0xba, 0x77, 0xd6, 0x26, 0xe1, 0x69, 0x14, 0x63, 0x55, 0x21, 0x0c, 0x7d
        };
        byte[] Rcon = new byte[]
        {
          0x8d, 0x01, 0x02, 0x04, 0x08, 0x10, 0x20, 0x40, 0x80, 0x1b, 0x36, 0x6c, 0xd8, 0xab, 0x4d, 0x9a,
          0x2f, 0x5e, 0xbc, 0x63, 0xc6, 0x97, 0x35, 0x6a, 0xd4, 0xb3, 0x7d, 0xfa, 0xef, 0xc5, 0x91, 0x39,
          0x72, 0xe4, 0xd3, 0xbd, 0x61, 0xc2, 0x9f, 0x25, 0x4a, 0x94, 0x33, 0x66, 0xcc, 0x83, 0x1d, 0x3a,
          0x74, 0xe8, 0xcb, 0x8d, 0x01, 0x02, 0x04, 0x08, 0x10, 0x20, 0x40, 0x80, 0x1b, 0x36, 0x6c, 0xd8,
          0xab, 0x4d, 0x9a, 0x2f, 0x5e, 0xbc, 0x63, 0xc6, 0x97, 0x35, 0x6a, 0xd4, 0xb3, 0x7d, 0xfa, 0xef,
          0xc5, 0x91, 0x39, 0x72, 0xe4, 0xd3, 0xbd, 0x61, 0xc2, 0x9f, 0x25, 0x4a, 0x94, 0x33, 0x66, 0xcc,
          0x83, 0x1d, 0x3a, 0x74, 0xe8, 0xcb, 0x8d, 0x01, 0x02, 0x04, 0x08, 0x10, 0x20, 0x40, 0x80, 0x1b,
          0x36, 0x6c, 0xd8, 0xab, 0x4d, 0x9a, 0x2f, 0x5e, 0xbc, 0x63, 0xc6, 0x97, 0x35, 0x6a, 0xd4, 0xb3,
          0x7d, 0xfa, 0xef, 0xc5, 0x91, 0x39, 0x72, 0xe4, 0xd3, 0xbd, 0x61, 0xc2, 0x9f, 0x25, 0x4a, 0x94,
          0x33, 0x66, 0xcc, 0x83, 0x1d, 0x3a, 0x74, 0xe8, 0xcb, 0x8d, 0x01, 0x02, 0x04, 0x08, 0x10, 0x20,
          0x40, 0x80, 0x1b, 0x36, 0x6c, 0xd8, 0xab, 0x4d, 0x9a, 0x2f, 0x5e, 0xbc, 0x63, 0xc6, 0x97, 0x35,
          0x6a, 0xd4, 0xb3, 0x7d, 0xfa, 0xef, 0xc5, 0x91, 0x39, 0x72, 0xe4, 0xd3, 0xbd, 0x61, 0xc2, 0x9f,
          0x25, 0x4a, 0x94, 0x33, 0x66, 0xcc, 0x83, 0x1d, 0x3a, 0x74, 0xe8, 0xcb, 0x8d, 0x01, 0x02, 0x04,
          0x08, 0x10, 0x20, 0x40, 0x80, 0x1b, 0x36, 0x6c, 0xd8, 0xab, 0x4d, 0x9a, 0x2f, 0x5e, 0xbc, 0x63,
          0xc6, 0x97, 0x35, 0x6a, 0xd4, 0xb3, 0x7d, 0xfa, 0xef, 0xc5, 0x91, 0x39, 0x72, 0xe4, 0xd3, 0xbd,
          0x61, 0xc2, 0x9f, 0x25, 0x4a, 0x94, 0x33, 0x66, 0xcc, 0x83, 0x1d, 0x3a, 0x74, 0xe8, 0xcb, 0x8d
        };
        public byte getSBoxValue(byte num)
        {
            return sbox[num];
        }
        public byte getSBoxInvert(byte num)
        {
            return rsbox[num];
        }
        public class ODRRequestItem
        {
            public long Id { get; set; }
            public string MeterSerialNumber { get; set; }
            public string RequestPayload { get; set; }
            public string APICommandType { get; set; }
        }

        // RequestPayload JSON ka structure
        public class ODRCommandValue
        {
            public string ObisCode { get; set; }
            public int ClassId { get; set; }
            public int AttributeId { get; set; }
            public string DataType { get; set; }
            public string Operation { get; set; }   // "Read" ya "Write"
            public string Value { get; set; }
        }

        public class ODRCommandPayload
        {
            public string MeterSerialNumber { get; set; }
            public string CommandCode { get; set; }
            public string CommandName { get; set; }
            public string CommandDesc { get; set; }
            public string module { get; set; }
            public string UserId { get; set; }
            public bool Is_Priority { get; set; }
            public ODRCommandValue commandValue { get; set; }
        }

        private const string ConnectionString =
            "Server=40.81.227.30,1433;Initial Catalog=HES_DB_RF;Integrated Security=False;" +
            "User Id=40.81.227.30;Password=Allied@2026;MultipleActiveResultSets=True;TrustServerCertificate=True";

        private void REQUESTMTR()
        {
            pendingRequests.Clear();

            string query = @"SELECT Id, meter_serial_number, RequestPayload, APICommandType
                      FROM ODRDataRequestDetail
                      WHERE IsProcessed = 0 AND CompletedOn IS NULL";

            try
            {
                using (SqlConnection conn = new SqlConnection(ConnectionString))
                using (SqlCommand cmd = new SqlCommand(query, conn))
                {
                    conn.Open();
                    using (SqlDataReader reader = cmd.ExecuteReader())
                    {
                        while (reader.Read())
                        {
                            ODRRequestItem item = new ODRRequestItem
                            {
                                Id = Convert.ToInt64(reader["Id"]),
                                MeterSerialNumber = reader["meter_serial_number"]?.ToString(),
                                RequestPayload = reader["RequestPayload"]?.ToString(),
                                APICommandType = reader["APICommandType"]?.ToString()
                            };
                            pendingRequests.Add(item);
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show("Error fetching pending requests: " + ex.Message);
            }

        }
        private void HES_CONFIGURATION_Load(object sender, EventArgs e)
        {
            ODRRequests();
        }

        string mttmake;
        string setting;
        string modee;
        string portt;
        int buadd;
        string encykey;
        private void CONNECT()
        {
            // NOTE: portt, buadd, hexek, hlspass ab SetMeterCredentials() se
            // pehle hi set ho chuke hote hai - yaha hardcode nahi karna
            association();
        }
        public void association()
        {
            TCPCOMMUNICATION = false;
            // bool success=false;
            //   IAsyncResult result;
            Xseconds = 20;
            net = false;
            //   backgroundWorker2.RunWorkerAsync();
            string ipv = portt;
            ipa = IPAddress.Parse(ipv);
            ipeh = new IPEndPoint(ipa, Convert.ToInt32(buadd));

            success = false;

            try
            {
                connection = new Socket(
                     AddressFamily.InterNetworkV6,
                     SocketType.Stream,
                     ProtocolType.Tcp);
                IAsyncResult result = connection.BeginConnect(ipa, Convert.ToInt32(buadd), null, null);

                success = result.AsyncWaitHandle.WaitOne(30000, true);

                if (connection.Connected)
                {
                    // connection.Connect(ipeh); 

                    net = true;
                }
            }
            catch (Exception o)
            {

            }
            // NOIPV6CSOEM() -> NoIPV6counter() -> NoIPV6di() cascade zaroori hai:
            // ye meter se actual invocation counter fetch karta hai aur invcuntr=true
            // set karta hai. Iske bina CSOEMTCP() ek KHAALI command bhejta hai
            // (kyunki uska AARQ-building code "if (invcuntr==true)" ke andar hai) -
            // isi wajah se pehle "association nahi ban rahi thi".
            // NoIPV6di() sirf application-level release bhejta hai, TCP socket
            // open hi rehta hai, isliye CSOEMTCP() usi connection pe chal sakta hai.
            if (connection.Connected)
            {
                NOIPV6CSOEM();
            }

            TCPCOMMUNICATION = connection.Connected && invcuntr;


        }

        private List<ODRRequestItem> pendingRequests = new List<ODRRequestItem>();


        public class MeterInfo
        {
            public string MeterSerialNumber { get; set; }
            public string IP_Address { get; set; }
            public string Port { get; set; }
            public string AuthenticationKey { get; set; }
            public string SystemTitle { get; set; }
            public string Password { get; set; }
        }


        private List<MeterInfo> meterInfoList = new List<MeterInfo>();

        private void METERINFO()
        {
            meterInfoList.Clear();

            foreach (var request in pendingRequests)
            {
                string query = @"SELECT IP_Address, Port, AuthenticationKey, SystemTitle, Password
                          FROM Meter_Info
                          WHERE meter_serial_number = @SerialNumber";

                try
                {
                    using (SqlConnection conn = new SqlConnection(ConnectionString))
                    using (SqlCommand cmd = new SqlCommand(query, conn))
                    {
                        cmd.Parameters.AddWithValue("@SerialNumber", request.MeterSerialNumber);
                        conn.Open();

                        using (SqlDataReader reader = cmd.ExecuteReader())
                        {
                            if (reader.Read())
                            {
                                MeterInfo info = new MeterInfo
                                {
                                    MeterSerialNumber = request.MeterSerialNumber,
                                    IP_Address = reader["IP_Address"]?.ToString(),
                                    Port = reader["Port"]?.ToString(),
                                    AuthenticationKey = reader["AuthenticationKey"]?.ToString(),
                                    SystemTitle = reader["SystemTitle"]?.ToString(),
                                    Password = reader["Password"]?.ToString()
                                };
                                meterInfoList.Add(info);
                            }
                        }
                    }
                }
                catch (Exception ex)
                {
                    MessageBox.Show($"Error fetching info for {request.MeterSerialNumber}: " + ex.Message);
                }
            }
        }

        // Meter_Info se aayi info ko connection variables mein daalta hai
        // (pehle ye sab CONNECT() mein hardcoded the)
        private void SetMeterCredentials(MeterInfo meter)
        {
            portt = meter.IP_Address;                       // IPv6 string
            buadd = 4059;              // port number

            // AuthenticationKey (ASCII) -> hex, jaise CMRI_Setting.cs mein hota hai
            byte[] keyBytes = System.Text.Encoding.ASCII.GetBytes(meter.AuthenticationKey);
            var hexBuilder = new StringBuilder();
            foreach (byte b in keyBytes)
                hexBuilder.Append(b.ToString("x2"));
            hexek = hexBuilder.ToString();

            // Password (hex format DB mein) -> raw ASCII string,
            // kyunki association wala code har character individually use karta hai
            byte[] passBytes = HexStringToByteArray(meter.Password);
            var passBuilder = new StringBuilder();
            foreach (byte b in passBytes)
                passBuilder.Append((char)b);
            hlspass = passBuilder.ToString();
        }

        string hexek = ""; string hexValue = ""; Int32 dl = 0;
        string hlspass;
        public void CSOEMTCP()
        {
            try
            {
                Array.Clear(recivbuf, 0, recivbuf.Length);
                string[] rcvArray1 = new string[0];
                int attemp = 0;
                bool dwnldsuccess = false, realdata = false;
                string chckdata = "";
                byte checksum = 0;
                string ch;
                byte[] gncmd = new byte[0];

                if (invcuntr == true)
                {
                    // string PAS = textBox1.Text;
                    string passs = "TEST1234TEST1234";
                    byte PASS1 = Convert.ToByte(Convert.ToChar(passs.Substring(0, 1)));
                    byte PASS2 = Convert.ToByte(Convert.ToChar(passs.Substring(1, 1)));
                    byte PASS3 = Convert.ToByte(Convert.ToChar(passs.Substring(2, 1)));
                    byte PASS4 = Convert.ToByte(Convert.ToChar(passs.Substring(3, 1)));
                    byte PASS5 = Convert.ToByte(Convert.ToChar(passs.Substring(4, 1)));
                    byte PASS6 = Convert.ToByte(Convert.ToChar(passs.Substring(5, 1)));
                    byte PASS7 = Convert.ToByte(Convert.ToChar(passs.Substring(6, 1)));
                    byte PASS8 = Convert.ToByte(Convert.ToChar(passs.Substring(7, 1)));
                    byte PASS9 = Convert.ToByte(Convert.ToChar(passs.Substring(8, 1)));
                    byte PASS10 = Convert.ToByte(Convert.ToChar(passs.Substring(9, 1)));
                    byte PASS11 = Convert.ToByte(Convert.ToChar(passs.Substring(10, 1)));
                    byte PASS12 = Convert.ToByte(Convert.ToChar(passs.Substring(11, 1)));
                    byte PASS13 = Convert.ToByte(Convert.ToChar(passs.Substring(12, 1)));
                    byte PASS14 = Convert.ToByte(Convert.ToChar(passs.Substring(13, 1)));
                    byte PASS15 = Convert.ToByte(Convert.ToChar(passs.Substring(14, 1)));
                    byte PASS16 = Convert.ToByte(Convert.ToChar(passs.Substring(15, 1)));

                    string hexValue = Invcounter.ToString("X");
                    if (hexValue.Length < 8)
                    {
                        int ln = 8 - hexValue.Length;
                        for (int y = 0; y < ln; y++)
                        {
                            hexValue = "0" + hexValue;
                        }
                    }
                    Invcounter++;
                    // textBox1.Text = Invcounter.ToString();
                    byte in1 = Convert.ToByte(hexValue.Substring(0, 2), 16);
                    byte in2 = Convert.ToByte(hexValue.Substring(2, 2), 16);
                    byte in3 = Convert.ToByte(hexValue.Substring(4, 2), 16);
                    byte in4 = Convert.ToByte(hexValue.Substring(6, 2), 16);


                    gncmd = new byte[] { 000, 001, 000, 048, 000, 001, 000, 095, 096, 093, 161, 009, 006, 007, 096, 133, 116, 005, 008, 001, 003, 166, 010, 004, 008, 082, 069, 078, 048, 048, 048, 048, 048, 138, 002, 007, 128, 139, 007, 096, 133, 116, 005, 008, 002, 002, 172, 018, 128, 016, 025, 043, 101, 081, 083, 030, 018, 003, 075, 004, 125, 053, 107, 070, 004, 024, 190, 035, 004, 033, 033, 031, 0x30, in1, in2, in3, in4 };



                    Int64 intValue = 1;




                    string K = "4145575F556E69636173744173736331";
                    string IV = "414C4C3132333435" + hexValue;//REN000

                    string AAD = "304145575F556E69636173744173736331";
                    IV = "52454E3030303030" + hexValue;//REN000
                    K = hexek;
                    AAD = "30" + hexek;
                    // string PT = "01000000065F1F040040B81FFFFF";
                    string PT = "01000000065F1F040000181DFFFF";

                    byte[] key1 = new byte[0];
                    byte[] nonce = new byte[0];
                    byte[] aad = new byte[0];
                    byte[] ciphertext = new byte[0];
                    byte[] tag = new byte[0];
                    key1 = HexStringToByteArray(K);

                    nonce = HexStringToByteArray(IV);
                    aad = HexStringToByteArray(AAD);

                    ciphertext = Encrypt(PT, key1, nonce, aad, out tag);
                    string ctResult = ByteArrayToHexString(ciphertext);
                    ctResult = ctResult.Substring(0, PT.Length);
                    string tResult = ByteArrayToHexString(tag);

                    for (int r = 0; r < ctResult.Length;)
                    {
                        byte PASS111 = Convert.ToByte(ctResult.Substring(r, 2), 16);
                        Array.Resize(ref gncmd, gncmd.Length + 1);
                        gncmd[gncmd.Length - 1] = PASS111;
                        r = r + 2;
                        ///190, 016, 004, 014, 001, 000, 000, 000, 006, 095, 031, 004, 000, 000, 184, 031, 255, 255, 000, 000, 126
                    }
                    for (int r = 0; r < tResult.Length - 8;)
                    {
                        byte PASS111 = Convert.ToByte(tResult.Substring(r, 2), 16);
                        Array.Resize(ref gncmd, gncmd.Length + 1);
                        gncmd[gncmd.Length - 1] = PASS111;
                        r = r + 2;
                        ///190, 016, 004, 014, 001, 000, 000, 000, 006, 095, 031, 004, 000, 000, 184, 031, 255, 255, 000, 000, 126
                    }



                }


                string[] rcvArray = new string[0];

                int payload = 0;


                newline = true;
                int gg = 1;


                newline = true;
                int bytes = gncmd.Length;

                byte[] comBuffer = new byte[bytes];
                Array.Copy(gncmd, comBuffer, gncmd.Length);

                try
                {
                    connection.Send(gncmd);
                    // Thread.Sleep(3000);
                    connection.ReceiveTimeout = 10000;
                    Int32 dl = 500;
                    WaitNSeconds(dl);
                    try
                    {

                        int hh = connection.Receive(recivbuf);

                        if ((recivbuf[0].ToString("X") != "41" && recivbuf[1].ToString("X") != "54"))
                        {
                            if (recivbuf.Length != 0)
                            {
                                for (int i = 0; i < hh; i++)
                                {
                                    string data = int.Parse(recivbuf[i].ToString()).ToString("X");
                                    if (data.Length == 1)
                                        data = "0" + data;
                                    Array.Resize(ref rcvArray1, rcvArray1.Length + 1);
                                    rcvArray1[rcvArray1.Length - 1] = data;
                                    chckdata = chckdata + data;
                                    if (realdata && rcvArray.Length == 3 && data == "FF")
                                    {
                                        rcvArray = new string[0];
                                        chckdata = "";
                                        realdata = false;
                                    }


                                    if (realdata)
                                    {
                                        Array.Resize(ref rcvArray, rcvArray.Length + 1);
                                        rcvArray[rcvArray.Length - 1] = data;
                                    }
                                    else if (chckdata.Length == 16 && chckdata.Contains("00010001003000"))
                                    {
                                        string pay = chckdata.Substring(12, 4);

                                        Int32 ftday = (Int32.Parse(pay.Substring(2, 2), NumberStyles.HexNumber));
                                        string SupportedParaInBin = Convert.ToString(Convert.ToInt16(pay.Substring(2, 2), 16), 2);
                                        if (SupportedParaInBin.Length < 8)
                                        {
                                            int zr = 8 - SupportedParaInBin.Length;
                                            for (int r = 0; r < zr; r++)
                                            {
                                                SupportedParaInBin = "0" + SupportedParaInBin;
                                            }
                                        }
                                        string SupportedParaInBin1 = Convert.ToString(Convert.ToInt16(pay.Substring(0, 2), 16), 2);

                                        string allst = SupportedParaInBin;
                                        string myhex = Convert.ToString(Convert.ToInt32(allst, 2), 16);
                                        Int32 ftday1 = (Int32.Parse(myhex, NumberStyles.HexNumber));

                                        payload = ftday1;

                                        realdata = true;


                                    }
                                    if (realdata == true && rcvArray1.Length == payload + 8)
                                    {
                                        dwnldsuccess = true;
                                        check = "high";
                                        if (check == "high")
                                        {
                                            Title = rcvArray[29] + rcvArray[30] + rcvArray[31] + rcvArray[32] + rcvArray[33] + rcvArray[34] + rcvArray[35] + rcvArray[36];
                                        }
                                        // break;
                                    }

                                }
                            }
                        }
                        else
                        {
                            attempt++;
                            attemp++;
                            dwnldsuccess = false;

                        }
                    }
                    catch (SocketException o)
                    {
                        attempt++;
                        attemp++;
                        dwnldsuccess = false;

                        //StrInTextBox = "Connection established but meter not respond..";
                        //  richTextBox1.SelectionColor = Color.Red;
                        // richTextBox1.SelectedText = Environment.NewLine + StrInTextBox;
                        // newline = true;

                    }
                }
                catch (SocketException o)
                {
                    StrInTextBox = "Server disconneted...";

                    scon = false;
                }
                //  }
                if (dwnldsuccess == true)
                {
                    try
                    {
                        byte[] bytesa = new byte[rcvArray1.Length];
                        for (int i = 0; i < rcvArray1.Length; i++)
                        {
                            bytesa[i] = (byte)Int32.Parse(rcvArray1[i], System.Globalization.NumberStyles.HexNumber);
                        }
                        //  bytesa = Array.ConvertAll(rcvArray, Byte.Parse);
                        int g = 3;

                        string SupportedParaInBin = Convert.ToString(Convert.ToInt32(rcvArray1[g], 16), 2);
                        while (SupportedParaInBin.Length < 8)
                            SupportedParaInBin = "0" + SupportedParaInBin;
                        if (SupportedParaInBin.Substring(SupportedParaInBin.Length - 1, 1) == "0")
                        {
                            desadd = desadd + 1;
                            SupportedParaInBin = Convert.ToString(Convert.ToInt32(rcvArray1[g + 1], 16), 2);
                            while (SupportedParaInBin.Length < 8)
                                SupportedParaInBin = "0" + SupportedParaInBin;
                            if (SupportedParaInBin.Substring(SupportedParaInBin.Length - 1, 1) == "0")
                            {
                                desadd = desadd + 1;
                                SupportedParaInBin = Convert.ToString(Convert.ToInt32(rcvArray1[g + 2], 16), 2);
                                while (SupportedParaInBin.Length < 8)
                                    SupportedParaInBin = "0" + SupportedParaInBin;
                                if (SupportedParaInBin.Substring(SupportedParaInBin.Length - 1, 1) == "0")
                                {
                                    desadd = desadd + 1;
                                    SupportedParaInBin = Convert.ToString(Convert.ToInt32(rcvArray1[g + 3], 16), 2);
                                    while (SupportedParaInBin.Length < 8)
                                        SupportedParaInBin = "0" + SupportedParaInBin;
                                    if (SupportedParaInBin.Substring(SupportedParaInBin.Length - 1, 1) == "0")
                                    {
                                        desadd = desadd + 1;
                                    }
                                    else
                                    {
                                        SupportedParaInBin = Convert.ToString(Convert.ToInt32(rcvArray1[g + 4], 16), 2);
                                        while (SupportedParaInBin.Length < 8)
                                            SupportedParaInBin = "0" + SupportedParaInBin;

                                    }
                                }
                            }
                            else
                            {

                            }

                        }
                        else
                        {
                            SupportedParaInBin = Convert.ToString(Convert.ToInt32(rcvArray1[g + 1], 16), 2);
                            while (SupportedParaInBin.Length < 8)
                                SupportedParaInBin = "0" + SupportedParaInBin;
                            if (SupportedParaInBin.Substring(SupportedParaInBin.Length - 1, 1) == "0")
                            {
                                soradd = soradd + 1;
                                SupportedParaInBin = Convert.ToString(Convert.ToInt32(rcvArray1[g + 2], 16), 2);
                                while (SupportedParaInBin.Length < 8)
                                    SupportedParaInBin = "0" + SupportedParaInBin;
                                if (SupportedParaInBin.Substring(SupportedParaInBin.Length - 1, 1) == "0")
                                {
                                    soradd = soradd + 1;
                                    SupportedParaInBin = Convert.ToString(Convert.ToInt32(rcvArray1[g + 3], 16), 2);
                                    while (SupportedParaInBin.Length < 8)
                                        SupportedParaInBin = "0" + SupportedParaInBin;
                                    if (SupportedParaInBin.Substring(SupportedParaInBin.Length - 1, 1) == "0")
                                    {
                                        soradd = soradd + 1;
                                        SupportedParaInBin = Convert.ToString(Convert.ToInt32(rcvArray1[g + 4], 16), 2);
                                        while (SupportedParaInBin.Length < 8)
                                            SupportedParaInBin = "0" + SupportedParaInBin;
                                    }
                                }
                            }
                        }

                        byte cm = 1;

                        string a = bytesa[6].ToString();
                        string b = bytesa[7].ToString();

                        string c = bytesa[bytesa.Length - 3].ToString();
                        string d = bytesa[bytesa.Length - 2].ToString();
                        string chlastdata = "";
                        string enformat = "";
                        hexValue = "";
                        if (a == Int32.Parse(rcvArray1[6], System.Globalization.NumberStyles.HexNumber).ToString() && b == Int32.Parse(rcvArray1[7], System.Globalization.NumberStyles.HexNumber).ToString() && c == Int32.Parse(rcvArray1[rcvArray1.Length - 3], System.Globalization.NumberStyles.HexNumber).ToString() && d == Int32.Parse(rcvArray1[rcvArray1.Length - 2], System.Globalization.NumberStyles.HexNumber).ToString())
                        {

                        }
                        else
                        {

                        }

                        if (rcvArray1.Length != 0 && dwnldsuccess == true)
                        {
                            attempt = 0;
                            newline = true;
                            StrInTextBox = "";



                            newline = true;

                            int bytes1 = rcvArray1.Length;
                            StrInTextBox = "";

                            string[] comBuffer1 = new string[bytes1];

                            Array.Copy(rcvArray1, comBuffer1, rcvArray1.Length);




                            for (int r = 0; r < comBuffer1.Length; r++)
                            {
                                StrInTextBox = StrInTextBox + " " + comBuffer1[r];
                            }

                            if (dwnldsuccess == true && check == "high" && rcvArray1[8] != "D8")
                            {

                                try
                                {
                                    dl = 1000;

                                    WaitNSeconds(dl);
                                    //bytesa
                                    UInt16 i;
                                    string passs = "Allied_Smartrv20";
                                    passs = hlspass;
                                    byte PASS1 = Convert.ToByte(Convert.ToChar(passs.Substring(0, 1)));
                                    byte PASS2 = Convert.ToByte(Convert.ToChar(passs.Substring(1, 1)));
                                    byte PASS3 = Convert.ToByte(Convert.ToChar(passs.Substring(2, 1)));
                                    byte PASS4 = Convert.ToByte(Convert.ToChar(passs.Substring(3, 1)));
                                    byte PASS5 = Convert.ToByte(Convert.ToChar(passs.Substring(4, 1)));
                                    byte PASS6 = Convert.ToByte(Convert.ToChar(passs.Substring(5, 1)));
                                    byte PASS7 = Convert.ToByte(Convert.ToChar(passs.Substring(6, 1)));
                                    byte PASS8 = Convert.ToByte(Convert.ToChar(passs.Substring(7, 1)));
                                    byte PASS9 = Convert.ToByte(Convert.ToChar(passs.Substring(8, 1)));
                                    byte PASS10 = Convert.ToByte(Convert.ToChar(passs.Substring(9, 1)));
                                    byte PASS11 = Convert.ToByte(Convert.ToChar(passs.Substring(10, 1)));
                                    byte PASS12 = Convert.ToByte(Convert.ToChar(passs.Substring(11, 1)));
                                    byte PASS13 = Convert.ToByte(Convert.ToChar(passs.Substring(12, 1)));
                                    byte PASS14 = Convert.ToByte(Convert.ToChar(passs.Substring(13, 1)));
                                    byte PASS15 = Convert.ToByte(Convert.ToChar(passs.Substring(14, 1)));
                                    byte PASS16 = Convert.ToByte(Convert.ToChar(passs.Substring(15, 1)));
                                    byte[] key = new byte[16] { PASS1, PASS2, PASS3, PASS4, PASS5, PASS6, PASS7, PASS8, PASS9, PASS10, PASS11, PASS12, PASS13, PASS14, PASS15, PASS16 };
                                    //  byte[] key = new byte[16] { 0x41, 0x65, 0x77, 0x5F, 0x4D, 0x31, 0x31, 0x5F, 0x44, 0x4C, 0x4D, 0x53, 0x32, 0x30, 0x31, 0x37 };
                                    byte[] outt = new byte[16] { 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00 };




                                    byte[] inn = new byte[0];// { 0x52, 0x45, 0x4E, 0x45, 0x53, 0x41, 0x53, 0x5F, 0x50, 0x36, 0x77, 0x52, 0x4A, 0x32, 0x31, 0x46 };
                                    byte[] buffer = new byte[16];
                                    if (comBuffer1[2] == "00")
                                    {
                                        for (int r = 62; r < comBuffer1.Length; r++)
                                        {
                                            Array.Resize(ref inn, inn.Length + 1);
                                            inn[inn.Length - 1] = bytesa[r];
                                        }
                                    }
                                    else if (comBuffer1[2] == "64")
                                    {
                                        for (int r = 65; r < comBuffer1.Length - 2; r++)
                                        {
                                            Array.Resize(ref inn, inn.Length + 1);
                                            inn[inn.Length - 1] = bytesa[r];
                                        }
                                    }
                                    AES_ECB_encrypt(inn, key, buffer, 16);
                                    string da = "";
                                    for (int ii = 0; ii < buffer.Length; ii++)
                                    {
                                        if (buffer[ii].ToString("X").Length == 1)
                                        {
                                            string vl = "0" + buffer[ii].ToString("X");
                                            da = da + vl;
                                        }
                                        else
                                        {
                                            da = da + buffer[ii].ToString("X");
                                        }
                                    }
                                    desrpytnew(key, buffer, da);

                                }
                                catch (Exception o)
                                {
                                    StrInTextBox = "";
                                    StrInTextBox = "......Corrupted Data";

                                }
                            }
                            else
                            {
                                aseass = false;
                            }
                        }
                    }
                    catch (Exception o)
                    {
                        //StrInTextBox = "";
                        MessageBox.Show("Download Failed...");
                    }
                }
            }
            catch (Exception o)
            {
                //StrInTextBox = "";
                MessageBox.Show("Download Failed...");
            }
        }
        bool aseass = false; uint AES256 = 2;
        byte[][] state = new byte[4][];
        public void AES_ECB_decrypt(byte[] input, byte[] key, byte[] output, UInt16 length)
        {
            for (int i = 0; i < state.Length; i++)
            {
                state[i] = new byte[4];
            }
            unsafe
            {
                Array.Copy(input, output, length);
                int len = 1;
                int j = 0;
                int ii = 0;
                int* pMyArray1 = (int*)state[0][0];
                byte g = 0;
                for (int i = 0; i < 16; i++)
                {
                    fixed (byte* pout = &output[i])
                        for (int index = 0; index < len; index++)
                        {

                            state[ii][j] = *pout;
                            if (j == 3)
                            {
                                j = 0;
                                ii++;
                            }
                            else
                            {
                                j++;
                            }

                        }
                }
                int* pMyArray = (int*)output[0];



            }


            Key = key;
            KeyExpansion();


            InvCipher();
            int u = 0;
            for (int i = 0; i < 4; i++)
            {

                for (int j = 0; j < 4; j++)
                {
                    output[u] = state[i][j];
                    u++;
                }
            }
        }
        public void AES_ECB_encrypt(byte[] input, byte[] key, byte[] output, UInt16 length)
        {
            for (int i = 0; i < state.Length; i++)
            {
                state[i] = new byte[4];
            }
            unsafe
            {
                Array.Copy(input, output, length);
                int len = 1;
                int j = 0;
                int ii = 0;
                int* pMyArray1 = (int*)state[0][0];
                byte g = 0;
                for (int i = 0; i < 16; i++)
                {
                    fixed (byte* pout = &output[i])
                        for (int index = 0; index < len; index++)
                        {

                            state[ii][j] = *pout;
                            if (j == 3)
                            {
                                j = 0;
                                ii++;
                            }
                            else
                            {
                                j++;
                            }

                        }
                }
                int* pMyArray = (int*)output[0];



            }


            Key = key;
            KeyExpansion();

            // The next function call encrypts the PlainText with the Key using AES algorithm.
            Cipher();
            int u = 0;
            for (int i = 0; i < 4; i++)
            {

                for (int j = 0; j < 4; j++)
                {
                    output[u] = state[i][j];
                    u++;
                }
            }

        }
        public void Cipher()
        {
            byte round = 0;

            // Add the First round key to the state before starting the rounds.
            AddRoundKey(0);

            // There will be Nr rounds.
            // The first Nr-1 rounds are identical.
            // These Nr-1 rounds are executed in the loop below.
            for (round = 1; round < Nr; ++round)
            {
                Subuints();
                ShiftRows();
                MixColumns();
                AddRoundKey(round);
            }

            // The last round is given below.
            // The MixColumns function is not here in the last round.
            Subuints();
            ShiftRows();
            AddRoundKey(Nr);
        }
        public void InvCipher()
        {
            byte round = 0;

            // Add the First round key to the state before starting the rounds.
            AddRoundKey(Nr);

            // There will be Nr rounds.
            // The first Nr-1 rounds are identical.
            // These Nr-1 rounds are executed in the loop below.
            Int16 hg = Convert.ToInt16(Nr - 1);
            byte hg1 = Convert.ToByte(hg);
            for (round = hg1; round > 0; --round)
            {
                InvShiftRows();
                InvSubBytes();
                AddRoundKey(round);
                InvMixColumns();
            }

            // The last round is given below.
            // The MixColumns function is not here in the last round.
            InvShiftRows();
            InvSubBytes();
            AddRoundKey(0);
        }
        public void InvSubBytes()
        {
            byte i, j;
            for (i = 0; i < 4; ++i)
            {
                for (j = 0; j < 4; ++j)
                {
                    (state)[j][i] = getSBoxInvert((state)[j][i]);
                }
            }
        }
        public void Subuints()
        {

            byte i, j;
            for (i = 0; i < 4; ++i)
            {
                for (j = 0; j < 4; ++j)
                {
                    (state)[j][i] = getSBoxValue((state)[j][i]);
                }
            }
        }
        public void ShiftRows()
        {
            uint temp;

            // Rotate first row 1 columns to left  
            temp = (state)[0][1];
            (state)[0][1] = (state)[1][1];
            (state)[1][1] = (state)[2][1];
            (state)[2][1] = (state)[3][1];
            (state)[3][1] = Convert.ToByte(temp);

            // Rotate second row 2 columns to left  
            temp = (state)[0][2];
            (state)[0][2] = (state)[2][2];
            (state)[2][2] = Convert.ToByte(temp);

            temp = (state)[1][2];
            (state)[1][2] = (state)[3][2];
            (state)[3][2] = Convert.ToByte(temp);

            // Rotate third row 3 columns to left
            temp = (state)[0][3];
            (state)[0][3] = (state)[3][3];
            (state)[3][3] = (state)[2][3];
            (state)[2][3] = (state)[1][3];
            (state)[1][3] = Convert.ToByte(temp);
        }
        public void InvShiftRows()
        {
            uint temp;

            // Rotate first row 1 columns to right
            temp = (state)[3][1];
            (state)[3][1] = (state)[2][1];
            (state)[2][1] = (state)[1][1];
            (state)[1][1] = (state)[0][1];
            (state)[0][1] = Convert.ToByte(temp); ;

            // Rotate second row 2 columns to right
            temp = (state)[0][2];
            (state)[0][2] = (state)[2][2];
            (state)[2][2] = Convert.ToByte(temp); ;

            temp = (state)[1][2];
            (state)[1][2] = (state)[3][2];
            (state)[3][2] = Convert.ToByte(temp); ;

            // Rotate third row 3 columns to right
            temp = (state)[0][3];
            (state)[0][3] = (state)[1][3];
            (state)[1][3] = (state)[2][3];
            (state)[2][3] = (state)[3][3];
            (state)[3][3] = Convert.ToByte(temp); ;
        }
        public byte xtime(byte x)
        {
            return Convert.ToByte(((x << 1 & 0x00FF) ^ (((x >> 7) & 1) * 0x1b)));
        }
        public void MixColumns()
        {
            byte i;
            byte Tmp, Tm, t;
            for (i = 0; i < 4; ++i)
            {
                t = (state)[i][0];
                Tmp = Convert.ToByte((state)[i][0] ^ (state)[i][1] ^ (state)[i][2] ^ (state)[i][3]);
                Tm = Convert.ToByte((state)[i][0] ^ (state)[i][1]); Tm = xtime(Tm); (state)[i][0] ^= Convert.ToByte(Tm ^ Tmp);
                Tm = Convert.ToByte((state)[i][1] ^ (state)[i][2]); Tm = xtime(Tm); (state)[i][1] ^= Convert.ToByte(Tm ^ Tmp);
                Tm = Convert.ToByte((state)[i][2] ^ (state)[i][3]); Tm = xtime(Tm); (state)[i][2] ^= Convert.ToByte(Tm ^ Tmp);
                Tm = Convert.ToByte((state)[i][3] ^ t); Tm = xtime(Tm); (state)[i][3] ^= Convert.ToByte(Tm ^ Tmp);
            }
        }
        public void InvMixColumns()
        {
            byte i;
            byte a, b, c, d;
            for (i = 0; i < 4; ++i)
            {
                a = (state)[i][0];
                b = (state)[i][1];
                c = (state)[i][2];
                d = (state)[i][3];

                (state)[i][0] = Convert.ToByte(Multiply(a, 0x0e) ^ Multiply(b, 0x0b) ^ Multiply(c, 0x0d) ^ Multiply(d, 0x09));
                (state)[i][1] = Convert.ToByte(Multiply(a, 0x09) ^ Multiply(b, 0x0e) ^ Multiply(c, 0x0b) ^ Multiply(d, 0x0d));
                (state)[i][2] = Convert.ToByte(Multiply(a, 0x0d) ^ Multiply(b, 0x09) ^ Multiply(c, 0x0e) ^ Multiply(d, 0x0b));
                (state)[i][3] = Convert.ToByte(Multiply(a, 0x0b) ^ Multiply(b, 0x0d) ^ Multiply(c, 0x09) ^ Multiply(d, 0x0e));
            }
        }
        public byte Multiply(byte x, byte y)
        {
            return Convert.ToByte((((y & 1) * x) ^
                 ((y >> 1 & 1) * xtime(x)) ^
                 ((y >> 2 & 1) * xtime(xtime(x))) ^
                 ((y >> 3 & 1) * xtime(xtime(xtime(x)))) ^
                 ((y >> 4 & 1) * xtime(xtime(xtime(xtime(x)))))));
        }
        public void AddRoundKey(byte round)
        {
            byte i, j;
            for (i = 0; i < 4; ++i)
            {
                for (j = 0; j < 4; ++j)
                {
                    (state)[i][j] ^= RoundKey[round * Nb * 4 + i * Nb + j];
                }
            }
        }
        byte[] RoundKey = new byte[176];
        byte[] Key = new byte[0];
        byte Nk = 4; byte Nb = 4; byte Nr = 10;
        public void KeyExpansion()
        {
            byte i, k;
            byte[] tempa = new byte[4]; // Used for the column/row operations

            // The first round key is the key itself.
            for (i = 0; i < Nk; ++i)
            {
                RoundKey[(i * 4) + 0] = Key[(i * 4) + 0];
                RoundKey[(i * 4) + 1] = Key[(i * 4) + 1];
                RoundKey[(i * 4) + 2] = Key[(i * 4) + 2];
                RoundKey[(i * 4) + 3] = Key[(i * 4) + 3];
            }

            // All other round keys are found from the previous round keys.
            //i == Nk
            for (; i < Nb * (Nr + 1); ++i)
            {
                {
                    tempa[0] = RoundKey[(i - 1) * 4 + 0];
                    tempa[1] = RoundKey[(i - 1) * 4 + 1];
                    tempa[2] = RoundKey[(i - 1) * 4 + 2];
                    tempa[3] = RoundKey[(i - 1) * 4 + 3];
                }

                if (i % Nk == 0)
                {
                    // This function shifts the 4 uints in a word to the left once.
                    // [a0,a1,a2,a3] becomes [a1,a2,a3,a0]

                    // Function RotWord()
                    {
                        k = tempa[0];
                        tempa[0] = tempa[1];
                        tempa[1] = tempa[2];
                        tempa[2] = tempa[3];
                        tempa[3] = k;
                    }

                    // SubWord() is a function that takes a four-uint input word and 
                    // applies the S-box to each of the four uints to produce an output word.

                    // Function Subword()
                    {
                        tempa[0] = getSBoxValue(tempa[0]);
                        tempa[1] = getSBoxValue(tempa[1]);
                        tempa[2] = getSBoxValue(tempa[2]);
                        tempa[3] = getSBoxValue(tempa[3]);
                    }

                    tempa[0] = Convert.ToByte(tempa[0] ^ Rcon[i / Nk]);
                }
                if ((AES256 == 1))
                    if (i % Nk == 4)
                    {
                        // Function Subword()
                        {
                            tempa[0] = getSBoxValue(tempa[0]);
                            tempa[1] = getSBoxValue(tempa[1]);
                            tempa[2] = getSBoxValue(tempa[2]);
                            tempa[3] = getSBoxValue(tempa[3]);
                        }
                    }
                {
                    RoundKey[i * 4 + 0] = Convert.ToByte(RoundKey[(i - Nk) * 4 + 0] ^ tempa[0]);
                    RoundKey[i * 4 + 1] = Convert.ToByte(RoundKey[(i - Nk) * 4 + 1] ^ tempa[1]);
                    RoundKey[i * 4 + 2] = Convert.ToByte(RoundKey[(i - Nk) * 4 + 2] ^ tempa[2]);
                    RoundKey[i * 4 + 3] = Convert.ToByte(RoundKey[(i - Nk) * 4 + 3] ^ tempa[3]);
                }
            }
        }
        Int64 Invcounter;
        bool notdata;
        bool incompletedata;
        string Title;
        private readonly Random _random = new Random();
        public int RandomNumber(int min, int max)
        {
            return _random.Next(min, max);
        }
        public string RandomString(int size, bool lowerCase = false)
        {
            var builder = new StringBuilder(size);

            // Unicode/ASCII Letters are divided into two blocks
            // (Letters 65–90 / 97–122):   
            // The first group containing the uppercase letters and
            // the second group containing the lowercase.  

            // char is a single Unicode character  
            char offset = lowerCase ? 'a' : 'A';
            const int lettersOffset = 26; // A...Z or a..z: length = 26  

            for (var i = 0; i < size; i++)
            {
                var @char = (char)_random.Next(offset, offset + lettersOffset);
                //   string nw = @char.ToString();
                builder.Append(@char);
            }

            return lowerCase ? builder.ToString().ToLower() : builder.ToString();
        }
        public static byte[] HexStringToByteArray(string hex)
        {
            int numberChars = hex.Length;
            byte[] bytes = new byte[numberChars / 2];
            for (int i = 0; i < numberChars; i += 2)
            {
                bytes[i / 2] = Convert.ToByte(hex.Substring(i, 2), 16);
            }
            return bytes;
        }
        public static string ByteArrayToHexString(byte[] bytes)
        {
            StringBuilder hex = new StringBuilder(bytes.Length * 2);
            foreach (byte b in bytes)
            {
                hex.AppendFormat("{0:X2}", b);
            }
            return hex.ToString();
        }
        public static byte[] Encrypt(string plaintext, byte[] key, byte[] nonce, byte[] aad, out byte[] tag)
        {
            GcmBlockCipher gcm = new GcmBlockCipher(new AesEngine());
            AeadParameters parameters = new AeadParameters(new KeyParameter(key), 128, nonce, aad);
            gcm.Init(true, parameters);
            byte[] plaintextBytes = HexStringToByteArray(plaintext);
            // byte[] plaintextBytes = Encoding.UTF8.GetBytes(plaintext);
            byte[] ciphertext = new byte[gcm.GetOutputSize(plaintextBytes.Length)];
            //  byte[] ciphertext = new byte[plaintextBytes.Length];
            int len = gcm.ProcessBytes(plaintextBytes, 0, plaintextBytes.Length, ciphertext, 0);
            gcm.DoFinal(ciphertext, len);

            tag = gcm.GetMac();
            return ciphertext;
        }

        // Encrypt() ka decrypt-wala counterpart. Wire par GCM tag 12 bytes (96-bit)
        // hota hai, isliye macSize=96 explicitly dena zaroori hai (16 bytes/128-bit
        // default se MAC verification fail ho jayegi).
        public static byte[] Decrypt(string cipherHexPlusTag, byte[] key, byte[] nonce, byte[] aad)
        {
            GcmBlockCipher gcm = new GcmBlockCipher(new AesEngine());
            AeadParameters parameters = new AeadParameters(new KeyParameter(key), 96, nonce, aad);
            gcm.Init(false, parameters);   // false = decrypt mode

            byte[] input = HexStringToByteArray(cipherHexPlusTag);
            byte[] output = new byte[gcm.GetOutputSize(input.Length)];
            int len = gcm.ProcessBytes(input, 0, input.Length, output, 0);
            len += gcm.DoFinal(output, len);

            byte[] result = new byte[len];
            Array.Copy(output, result, len);
            return result;
        }

        // OBIS string ("0.0.94.96.19.255") ko 6 raw bytes mein todta hai
        private byte[] ObisToBytes(string obis)
        {
            string[] parts = obis.Split('.');
            if (parts.Length != 6)
                throw new ArgumentException("OBIS code must have 6 parts: " + obis);

            byte[] result = new byte[6];
            for (int i = 0; i < 6; i++)
                result[i] = (byte)int.Parse(parts[i]);
            return result;
        }

        // DataType + Value(string) ko sahi tag+bytes mein convert karta hai (Write ke liye)
        private byte[] EncodeValue(string dataType, string value)
        {
            switch (dataType.ToLower())
            {
                case "push-schedule":
                    {
                        List<(byte hour, byte minute)> slots = new List<(byte, byte)>();

                        switch (value.Trim().ToLower())
                        {
                            case "15min":
                                slots.AddRange(new[] { (0xFF, 0x00), (0xFF, 0x0F), (0xFF, 0x1E), (0xFF, 0x2D) }.Select(t => ((byte)t.Item1, (byte)t.Item2)));
                                break;
                            case "30min":
                                slots.AddRange(new[] { (0xFF, 0x00), (0xFF, 0x1E) }.Select(t => ((byte)t.Item1, (byte)t.Item2)));
                                break;
                            case "1hour":
                                slots.Add((0xFF, 0x00));
                                break;
                            case "4hour":
                                slots.AddRange(new[] { (0x00, 0x00), (0x04, 0x00), (0x08, 0x00), (0x0C, 0x00), (0x10, 0x00), (0x14, 0x00) }.Select(t => ((byte)t.Item1, (byte)t.Item2)));
                                break;
                            case "8hour":
                                slots.AddRange(new[] { (0x00, 0x00), (0x08, 0x00), (0x10, 0x00) }.Select(t => ((byte)t.Item1, (byte)t.Item2)));
                                break;
                            case "12hour":
                                slots.AddRange(new[] { (0x00, 0x00), (0x0C, 0x00) }.Select(t => ((byte)t.Item1, (byte)t.Item2)));
                                break;
                            case "daily":
                                slots.Add((0x00, 0x00));
                                break;
                            case "disabled":
                                break;   // khaali array = push band
                            default:
                                throw new NotSupportedException("Unknown push-schedule value: " + value);
                        }

                        List<byte> result = new List<byte> { 0x01, (byte)slots.Count };   // array, N elements
                        foreach (var slot in slots)
                        {
                            result.AddRange(new byte[] {
                0x02, 0x02,                                   // structure, 2 fields
                0x09, 0x04, slot.hour, slot.minute, 0x00, 0x00,  // time: hour,min,sec=00,hund=00
                0x09, 0x05, 0xFF, 0xFF, 0xFF, 0xFF, 0xFF          // date: har din/mahina/saal
            });
                        }
                        return result.ToArray();
                    }
                case "push-ip":
                    {
                        byte[] ipBytes = System.Text.Encoding.ASCII.GetBytes(value);
                        byte[] result = new byte[6 + ipBytes.Length];
                        result[0] = 0x02; result[1] = 0x03;        // structure, 3 fields
                        result[2] = 0x16; result[3] = 0x00;         // enum(service) = 0
                        result[4] = 0x09; result[5] = (byte)ipBytes.Length;  // octet-string(destination), length
                        Array.Copy(ipBytes, 0, result, 6, ipBytes.Length);
                        Array.Resize(ref result, result.Length + 2);
                        result[result.Length - 2] = 0x16; result[result.Length - 1] = 0x00;   // enum(message) = 0
                        return result;
                    }
                case "single-action-schedule":
                    {
                        string[] parts = value.Split(',');
                        ushort year = Convert.ToUInt16(parts[0]);
                        byte month = Convert.ToByte(parts[1]);
                        byte day = Convert.ToByte(parts[2]);
                        byte hour = Convert.ToByte(parts[3]);
                        byte minute = Convert.ToByte(parts[4]);
                        byte[] yearBytes = BitConverter.GetBytes(year);
                        Array.Reverse(yearBytes);

                        return new byte[] {
            0x01, 0x01,
            0x02, 0x02,
            0x09, 0x04, hour, minute, 0xFF, 0xFF,
            0x09, 0x05, yearBytes[0], yearBytes[1], month, day, 0xFF
        };
                    }
                case "clock":
                    {
                        byte[] yearBytes;
                        byte month, day, hour, minute, second;

                        if (value.Trim().ToLower() == "auto")
                        {
                            DateTime now = DateTime.Now;
                            yearBytes = BitConverter.GetBytes((ushort)now.Year);
                            Array.Reverse(yearBytes);
                            month = (byte)now.Month;
                            day = (byte)now.Day;
                            hour = (byte)now.Hour;
                            minute = (byte)now.Minute;
                            second = (byte)now.Second;
                        }
                        else
                        {
                            string[] parts = value.Split(',');
                            yearBytes = BitConverter.GetBytes(Convert.ToUInt16(parts[0]));
                            Array.Reverse(yearBytes);
                            month = Convert.ToByte(parts[1]);
                            day = Convert.ToByte(parts[2]);
                            hour = Convert.ToByte(parts[3]);
                            minute = Convert.ToByte(parts[4]);
                            second = Convert.ToByte(parts[5]);
                        }

                        return new byte[] 
                        {
                            0x09, 0x0B,                          // octet-string, length=11
                            yearBytes[0], yearBytes[1],
                            month, day,
                            0xFF,                                // day-of-week = not specified
                            hour, minute, second,
                            0xFF, 0xFF, 0xFF                      // hundredths + deviation = not specified
                        };
                    }
                case "billing-schedule":
                    {
                        string[] parts = value.Split(',');
                        byte day = Convert.ToByte(parts[0]);
                        byte hour = Convert.ToByte(parts[1]);
                        byte minute = Convert.ToByte(parts[2]);

                        return new byte[]
                        {
                            0x01, 0x01,                                   // array, 1 element
                            0x02, 0x02,                                   // structure, 2 fields
                            0x09, 0x04, hour, minute, 0xFF, 0xFF,         // time: hour,min,sec=FF,hundredths=FF
                            0x09, 0x05, 0xFF, 0xFF, 0xFF, day, 0xFF       // date: year=FFFF,month=FF,day,weekday=FF
                        };
                    }
                case "unsigned":               // uint8
                    return new byte[] { 0x11, Convert.ToByte(value) };

                case "long-unsigned":          // uint16
                    {
                        ushort v = Convert.ToUInt16(value);
                        byte[] vb = BitConverter.GetBytes(v);
                        Array.Reverse(vb);      // DLMS = big-endian
                        return new byte[] { 0x12, vb[0], vb[1] };
                    }

                case "integer":                // int8
                    return new byte[] { 0x0F, unchecked((byte)Convert.ToSByte(value)) };

                case "double-long-unsigned":   // uint32
                    {
                        uint v = Convert.ToUInt32(value);
                        byte[] vb = BitConverter.GetBytes(v);
                        Array.Reverse(vb);
                        return new byte[] { 0x06, vb[0], vb[1], vb[2], vb[3] };
                    }

                case "double-long":             // int32
                    {
                        int v = Convert.ToInt32(value);
                        byte[] vb = BitConverter.GetBytes(v);
                        Array.Reverse(vb);
                        return new byte[] { 0x05, vb[0], vb[1], vb[2], vb[3] };
                    }

                case "octet-string":
                case "visible-string":
                    {
                        byte tagByte = dataType.ToLower() == "octet-string" ? (byte)0x09 : (byte)0x0A;
                        byte[] textBytes = System.Text.Encoding.ASCII.GetBytes(value);
                        byte[] result = new byte[2 + textBytes.Length];
                        result[0] = tagByte;
                        result[1] = (byte)textBytes.Length;
                        Array.Copy(textBytes, 0, result, 2, textBytes.Length);
                        return result;
                    }

                default:
                    throw new NotSupportedException("Unknown DataType: " + dataType);
            }
        }

        // Read response ko readable (dataType, value) mein todta hai
        private (string dataType, string value) DecodeValue(string hex)
        {
            string tag = hex.Substring(0, 2);
            string rest = hex.Substring(2);

            switch (tag)
            {
                case "11": return ("unsigned", Convert.ToInt32(rest.Substring(0, 2), 16).ToString());
                case "12": return ("long-unsigned", Convert.ToInt32(rest.Substring(0, 4), 16).ToString());
                case "0F": return ("integer", ((sbyte)Convert.ToByte(rest.Substring(0, 2), 16)).ToString());
                case "06": return ("double-long-unsigned", Convert.ToUInt32(rest.Substring(0, 8), 16).ToString());
                case "05": return ("double-long", Convert.ToInt32(rest.Substring(0, 8), 16).ToString());
                case "09":
                case "0A":
                    {
                        int len = Convert.ToInt32(rest.Substring(0, 2), 16);
                        string dataHex = rest.Substring(2, len * 2);
                        byte[] bytes = HexStringToByteArray(dataHex);
                        string text = System.Text.Encoding.ASCII.GetString(bytes);
                        return (tag == "09" ? "octet-string" : "visible-string", text);
                    }
                default:
                    return ("unknown(" + tag + ")", rest);
            }
        }

        // Generic PT (DLMS APDU payload) builder - Read ya Write dono
        private string BuildPT(ODRCommandPayload cmd)
        {
            byte[] obisBytes = ObisToBytes(cmd.commandValue.ObisCode);
            byte[] classIdBytes = BitConverter.GetBytes((ushort)cmd.commandValue.ClassId);
            Array.Reverse(classIdBytes);

            string classIdHex = ByteArrayToHexString(classIdBytes);
            string obisHex = ByteArrayToHexString(obisBytes);
            string attrIdHex = ((byte)cmd.commandValue.AttributeId).ToString("X2");

            if (cmd.commandValue.Operation.Equals("Read", StringComparison.OrdinalIgnoreCase))
            {
                return "C001C1" + classIdHex + obisHex + attrIdHex + "00";
            }
            else if (cmd.commandValue.Operation.Equals("Write", StringComparison.OrdinalIgnoreCase))
            {
                byte[] valueBytes = EncodeValue(cmd.commandValue.DataType, cmd.commandValue.Value);
                string valueHex = ByteArrayToHexString(valueBytes);
                return "C101C1" + classIdHex + obisHex + attrIdHex + "00" + valueHex;
            }
            else if (cmd.commandValue.Operation.Equals("Action", StringComparison.OrdinalIgnoreCase))
            {
                byte[] valueBytes = EncodeValue(cmd.commandValue.DataType, cmd.commandValue.Value);
                string valueHex = ByteArrayToHexString(valueBytes);
                // ActionRequest: C3 01 C1 [classid][obis][method-id][params-present=01][value]
                return "C301C1" + classIdHex + obisHex + attrIdHex + "01" + valueHex;
            }
            else
            {
                throw new NotSupportedException("Unknown Operation: " + cmd.commandValue.Operation);
            }
        }

        // hex string ko byte array mein convert karke gncmd ke end mein jodta hai
        private void AppendHexBytes(ref byte[] arr, string hex)
        {
            for (int r = 0; r < hex.Length; r += 2)
            {
                Array.Resize(ref arr, arr.Length + 1);
                arr[arr.Length - 1] = Convert.ToByte(hex.Substring(r, 2), 16);
            }
        }

        // Meter par ek command (Read ya Write) execute karta hai.
        // Association (CONNECT()) pehle se ho chuki honi chahiye.
        // Return: (success, response value ya error detail)
        private (bool success, string response) ExecuteODRCommand(ODRCommandPayload cmd)
        {
            try
            {
                // Har command se pehle CSOEMTCP() chalta hai - ye fresh Title +
                // invocation-counter handshake karta hai (real code mein 5+ jagah
                // yehi pattern hai, ek baar association mein nahi)
                Title = null;
                CSOEMTCP();

                if (string.IsNullOrEmpty(Title))
                    return (false, "Handshake (CSOEMTCP) failed - Title not received from meter");

                string pt = BuildPT(cmd);

                // ---- Command encrypt + send ----
                string localHexValue = Invcounter.ToString("X").PadLeft(8, '0');
                Invcounter++;

                byte in1 = Convert.ToByte(localHexValue.Substring(0, 2), 16);
                byte in2 = Convert.ToByte(localHexValue.Substring(2, 2), 16);
                byte in3 = Convert.ToByte(localHexValue.Substring(4, 2), 16);
                byte in4 = Convert.ToByte(localHexValue.Substring(6, 2), 16);

                byte[] key1 = HexStringToByteArray(hexek);
                byte[] nonce = HexStringToByteArray("52454E3030303030" + localHexValue);
                byte[] aad = HexStringToByteArray("30" + hexek);
                byte[] tag;
                byte[] ciphertext = Encrypt(pt, key1, nonce, aad, out tag);
                string ctHex = ByteArrayToHexString(ciphertext).Substring(0, pt.Length);
                string tagHex = ByteArrayToHexString(tag).Substring(0, 24);
                byte gloTag = cmd.commandValue.Operation.Equals("Read", StringComparison.OrdinalIgnoreCase) ? (byte)0xC8
            : cmd.commandValue.Operation.Equals("Action", StringComparison.OrdinalIgnoreCase) ? (byte)0xCB
            : (byte)0xC9;
                //byte gloTag = cmd.commandValue.Operation.Equals("Read", StringComparison.OrdinalIgnoreCase) ? (byte)0xC8 : (byte)0xC9;
                int cipheredContentLen = 1 + 4 + (ctHex.Length / 2) + (tagHex.Length / 2);

                byte[] gncmd = new byte[]
                {
                    0x00, 0x01,
                    0x00, 0x30,
                    0x00, 0x01,
                    0x00, 0x00,
                    gloTag,
                    (byte)cipheredContentLen,
                    0x30
                };
                AppendHexBytes(ref gncmd, localHexValue);
                AppendHexBytes(ref gncmd, ctHex);
                AppendHexBytes(ref gncmd, tagHex);

                gncmd[7] = (byte)(gncmd.Length - 8);
                //byte[] gncmd = new byte[] { 0x00, 0x01, 0x00, 0x30, 0x00, 0x01, 0x00, 0x20, 0xC9, 0x1E, 0x30, in1, in2, in3, in4 };

                //byte[] key1 = HexStringToByteArray(hexek);
                //byte[] nonce = HexStringToByteArray("52454E3030303030" + localHexValue);
                //byte[] aad = HexStringToByteArray("30" + hexek);
                //byte[] tag;
                //byte[] ciphertext = Encrypt(pt, key1, nonce, aad, out tag);
                //string ctHex = ByteArrayToHexString(ciphertext).Substring(0, pt.Length);
                //string tagHex = ByteArrayToHexString(tag);

                //AppendHexBytes(ref gncmd, ctHex);
                //AppendHexBytes(ref gncmd, tagHex.Substring(0, tagHex.Length - 8));   // 16-byte tag -> 12-byte (wire format)

                //gncmd[7] = (byte)(gncmd.Length - 8);
                MessageBox.Show("OUTGOING COMMAND:\n" + ByteArrayToHexString(gncmd));
                connection.Send(gncmd);
                connection.ReceiveTimeout = 10000;
                WaitNSeconds(2000);

                // ---- Response receive ----
                Array.Clear(recivbuf, 0, recivbuf.Length);
                int hh = connection.Receive(recivbuf);

                string chckdata = "";
                int payload = 0;
                bool realdata = false;
                bool gotResponse = false;
                int totalBytes = 0;

                for (int i = 0; i < hh; i++)
                {
                    string data = int.Parse(recivbuf[i].ToString()).ToString("X");
                    if (data.Length == 1) data = "0" + data;
                    chckdata += data;
                    totalBytes++;

                    if (!realdata && chckdata.Length == 16 && chckdata.Contains("00010001003000"))
                    {
                        string pay = chckdata.Substring(12, 4);
                        string bin = Convert.ToString(Convert.ToInt16(pay.Substring(2, 2), 16), 2).PadLeft(8, '0');
                        payload = Convert.ToInt32(bin, 2);
                        realdata = true;
                    }

                    if (realdata && totalBytes == payload + 8)
                    {
                        gotResponse = true;
                        break;
                    }
                }

                if (!gotResponse)
                    return (false, "No response from meter");
                //return (false, $"RAW RESPONSE (len={chckdata.Length} chars): {chckdata}");
                // ---- Response decrypt ----
                MessageBox.Show(chckdata);
                // string chlastdata = chckdata;
                //if (chlastdata.Substring(18, 2) == "82")
                //    chlastdata = chlastdata.Remove(0, 24);
                //else if (chlastdata.Substring(18, 2) == "81")
                //    chlastdata = chlastdata.Remove(0, 22);
                //else
                //    chlastdata = chlastdata.Remove(0, 20);

                //string respCounterHex = chlastdata.Substring(0, 8);
                //string encryptedApdu = chlastdata.Remove(0, 8);
                // TCP wrapper mode mein hamesha fixed structure hoti hai:
                // wrapper(8B) + tag(1B) + contentLen(1B) + secCtrl(1B) + counter(4B) + ciphertext+tag
                string chlastdata = chckdata.Remove(0, 20);   // wrapper+tag+contentLen (10 bytes) hata do
                string secCtrlHex = chlastdata.Substring(0, 2);       // security-control byte
                string respCounterHex = chlastdata.Substring(2, 8);    // invocation counter (4 bytes)
                string encryptedApdu = chlastdata.Remove(0, 10);        // baaki = ciphertext + tag

                byte[] rKey = HexStringToByteArray(hexek);
                byte[] rNonce = HexStringToByteArray(Title + respCounterHex);
                byte[] rAad = HexStringToByteArray("30" + hexek);
                byte[] decrypted = Decrypt(encryptedApdu, rKey, rNonce, rAad);
                string decryptedHex = ByteArrayToHexString(decrypted);

                if (cmd.commandValue.Operation.Equals("Write", StringComparison.OrdinalIgnoreCase) || cmd.commandValue.Operation.Equals("Action", StringComparison.OrdinalIgnoreCase))
                {
                    // Confirmed: C7 01 C1 [result] - result==00 matlab success
                    string resultCode = decryptedHex.Substring(6, 2);
                    return (resultCode == "00", resultCode == "00" ? "Success" : "Meter error code " + resultCode);
                }
                else
                {
                    // Confirmed: C4 01 C1 [access-result][data-type][value]
                    string accessResult = decryptedHex.Substring(6, 2);
                    if (accessResult != "00")
                        return (false, "Meter error code " + accessResult);

                    var decoded = DecodeValue(decryptedHex.Substring(8));
                    return (true, decoded.value);
                }
            }
            catch (Exception ex)
            {
                return (false, "Exception: " + ex.Message);
            }
        }

        // Ek request ka status DB mein update karta hai - Id se exact row target karta hai
        private void UpdateODRStatus(ODRRequestItem request, int status, string errorMessage = null, string responsePayload = null)
        {
            string query = @"UPDATE ODRDataRequestDetail
                              SET IsProcessed = @Status,
                                  CompletedOn = @CompletedOn,
                                  ErrorMessage = @ErrorMessage,
                                  ResponsePayload = @ResponsePayload
                              WHERE Id = @Id";

            try
            {
                using (SqlConnection conn = new SqlConnection(ConnectionString))
                using (SqlCommand cmd = new SqlCommand(query, conn))
                {
                    cmd.Parameters.AddWithValue("@Status", status);
                    cmd.Parameters.AddWithValue("@CompletedOn", DateTime.Now);
                    cmd.Parameters.AddWithValue("@ErrorMessage", (object)errorMessage ?? DBNull.Value);
                    cmd.Parameters.AddWithValue("@ResponsePayload", (object)responsePayload ?? DBNull.Value);
                    cmd.Parameters.AddWithValue("@Id", request.Id);
                    conn.Open();
                    cmd.ExecuteNonQuery();
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Error updating status for {request.MeterSerialNumber}: " + ex.Message);
            }
        }

        // MAIN ORCHESTRATOR - poora flow yahi chalata hai:
        // pending requests laao -> meter-wise group karo -> har meter se connect karo ->
        // uske saare pending requests ek-ek karke execute karo -> DB update karo -> agle meter pe badho
        private void ODRRequests()
        {
            REQUESTMTR();
            METERINFO();

            var groupedByMeter = pendingRequests.GroupBy(r => r.MeterSerialNumber);

            foreach (var meterGroup in groupedByMeter)
            {
                string serialNumber = meterGroup.Key;
                MeterInfo meter = meterInfoList.FirstOrDefault(m => m.MeterSerialNumber == serialNumber);

                if (meter == null)
                {
                    foreach (var req in meterGroup)
                        UpdateODRStatus(req, 3, "Meter_Info not found for this serial number");
                    continue;
                }

                bool connected = false;
                try
                {
                    SetMeterCredentials(meter);
                    CONNECT();
                    connected = TCPCOMMUNICATION;
                }
                catch (Exception ex)
                {
                    connected = false;
                    foreach (var req in meterGroup)
                        UpdateODRStatus(req, 3, "Connect failed: " + ex.Message);
                    continue;
                }

                if (!connected)
                {
                    foreach (var req in meterGroup)
                        UpdateODRStatus(req, 3, "Could not connect/associate with meter");
                    continue;
                }

                foreach (var req in meterGroup)
                {
                    try
                    {
                        ODRCommandPayload payload = JsonConvert.DeserializeObject<ODRCommandPayload>(req.RequestPayload);
                        var result = ExecuteODRCommand(payload);
                        UpdateODRStatus(req, result.success ? 2 : 3, result.success ? null : result.response, result.response);
                    }
                    catch (Exception ex)
                    {
                        UpdateODRStatus(req, 3, "Exception: " + ex.Message);
                    }
                }

                try { connection.Close(); } catch { }
            }
        }

        bool scon = true;
        bool invcuntr = false;
        byte[] recivbuf = new byte[1000];
        Socket connection;
        int attempt = 0;
        public void NOIPV6CSOEM()
        {
            try
            {
                string[] rcvArray1 = new string[0];
                int attemp = 0;
                bool dwnldsuccess = false, realdata = false;
                string chckdata = "";
                byte checksum = 0;
                string ch;
                byte[] gncmd = new byte[0];



                gncmd = new byte[] { 0x00, 0x01, 0x00, 0x10, 0x00, 0x01, 0x00, 0x1f, 0x60, 0x1d, 0xa1, 0x09, 0x06, 0x07, 0x60, 0x85, 0x74, 0x05, 0x08, 0x01, 0x01, 0xbe, 0x10, 0x04, 0x0e, 0x01, 0x00, 0x00, 0x00, 0x06, 0x5f, 0x1f, 0x04, 0x00, 0x00, 0x18, 0x1d, 0xff, 0xff };

                string[] rcvArray = new string[0];

                int payload = 0;
                connection.Send(gncmd);

                newline = true;

                newline = true;
                int bytes = gncmd.Length;

                byte[] comBuffer = new byte[bytes];

                Array.Copy(gncmd, comBuffer, gncmd.Length);

                connection.ReceiveTimeout = 5000;
                Int32 dl = 3000;
                WaitNSeconds(dl);
                //  Thread.Sleep(5);
                try
                {
                    int hh = connection.Receive(recivbuf);

                    if (recivbuf.Length != 0)
                    {
                        for (int i = 0; i < hh; i++)
                        {
                            string data = int.Parse(recivbuf[i].ToString()).ToString("X");

                            if (data.Length == 1)
                                data = "0" + data;
                            Array.Resize(ref rcvArray1, rcvArray1.Length + 1);
                            rcvArray1[rcvArray1.Length - 1] = data;
                            chckdata = chckdata + data;
                            if (realdata && rcvArray.Length == 3 && data == "FF")
                            {
                                rcvArray = new string[0];
                                chckdata = "";
                                realdata = false;
                            }

                            if (realdata)
                            {
                                Array.Resize(ref rcvArray, rcvArray.Length + 1);
                                rcvArray[rcvArray.Length - 1] = data;
                            }//00 01 00 01 00 10 00
                            else if (chckdata.Length == 16 && chckdata.Contains("000100010010"))
                            {
                                string pay = chckdata.Substring(12, 4);

                                Int32 ftday = (Int32.Parse(pay.Substring(2, 2), NumberStyles.HexNumber));
                                string SupportedParaInBin = Convert.ToString(Convert.ToInt16(pay.Substring(2, 2), 16), 2);
                                if (SupportedParaInBin.Length < 8)
                                {
                                    int zr = 8 - SupportedParaInBin.Length;
                                    for (int r = 0; r < zr; r++)
                                    {
                                        SupportedParaInBin = "0" + SupportedParaInBin;
                                    }
                                }
                                string SupportedParaInBin1 = Convert.ToString(Convert.ToInt16(pay.Substring(0, 2), 16), 2);

                                string allst = SupportedParaInBin;
                                string myhex = Convert.ToString(Convert.ToInt32(allst, 2), 16);
                                Int32 ftday1 = (Int32.Parse(myhex, NumberStyles.HexNumber));

                                payload = ftday1;

                                realdata = true;

                            }
                            if (realdata == true && rcvArray1.Length == payload + 8)
                            {
                                dwnldsuccess = true;


                            }

                        }
                    }

                }
                catch (SocketException o)
                {
                    //  File.AppendAllText(Error_TextfileName, Convert.ToString(o) + "\r\n");
                    attemp++;
                    dwnldsuccess = false;


                    newline = true;
                    //    backgroundWorker2.ReportProgress(0);
                    StrInTextBox = "Received UA frame  - ..";


                    checkcosem = false;
                    // progressBar1.Value = 100;
                }

                // }
                if (dwnldsuccess == true)
                {

                    byte[] bytesa = new byte[rcvArray1.Length];

                    byte cm = 1;

                    if (rcvArray1.Length != 0 && dwnldsuccess == true)
                    {
                        //  button2.Enabled = true;
                        newline = true;
                        StrInTextBox = "Received UA frame  - ...(OK)";

                        checkcosem = true;

                        newline = true;

                        int bytes1 = rcvArray1.Length;
                        StrInTextBox = "";

                        string[] comBuffer1 = new string[bytes1];

                        Array.Copy(rcvArray1, comBuffer1, rcvArray1.Length);

                        for (int r = 0; r < comBuffer1.Length; r++)
                        {
                            StrInTextBox = StrInTextBox + " " + comBuffer1[r];
                        }

                    }
                    // NoIPV6Invocationcounter();
                    NoIPV6counter();
                    //  NoIPV6di();
                    // IPV6di();
                }
            }
            catch (Exception o)
            {
                //MessageBox.Show("Connection not established..");
            }
        }
        public void NoIPV6counter()
        {
            try
            {
                Array.Clear(recivbuf, 0, recivbuf.Length);
                string[] rcvArray1 = new string[0];
                //    recivbuf = new byte[0];
                int attemp = 0;
                bool dwnldsuccess = false, realdata = false;
                string chckdata = "";
                byte checksum = 0;
                string ch;
                byte[] gncmd = new byte[0];

                gncmd = new byte[] { 0x00, 0x01, 0x00, 0x10, 0x00, 0x01, 0x00, 0x0D, 0xC0, 0x01, 0xC1, 0x00, 0x01, 0x00, 0x00, 0x2B, 0x01, 0x03, 0xFF, 0x02, 0x00 };

                string[] rcvArray = new string[0];

                int payload = 0;
                connection.Send(gncmd);



                newline = true;
                int bytes = gncmd.Length;

                byte[] comBuffer = new byte[bytes];


                Array.Copy(gncmd, comBuffer, gncmd.Length);

                connection.ReceiveTimeout = 8000;

                try
                {

                    int hh = connection.Receive(recivbuf);
                    if (recivbuf.Length != 0)
                    {
                        for (int i = 0; i <= hh; i++)
                        {
                            string data = int.Parse(recivbuf[i].ToString()).ToString("X");

                            if (data.Length == 1)
                                data = "0" + data;
                            Array.Resize(ref rcvArray1, rcvArray1.Length + 1);
                            rcvArray1[rcvArray1.Length - 1] = data;
                            chckdata = chckdata + data;
                            if (realdata && rcvArray.Length == 3 && data == "FF")
                            {
                                rcvArray = new string[0];
                                chckdata = "";
                                realdata = false;
                            }

                            if (realdata)
                            {
                                Array.Resize(ref rcvArray, rcvArray.Length + 1);
                                rcvArray[rcvArray.Length - 1] = data;
                            }
                            else if (chckdata.Length == 16 && chckdata.Contains("00010001001000"))
                            {
                                string pay = chckdata.Substring(12, 4);

                                Int32 ftday = (Int32.Parse(pay.Substring(2, 2), NumberStyles.HexNumber));
                                string SupportedParaInBin = Convert.ToString(Convert.ToInt16(pay.Substring(2, 2), 16), 2);
                                if (SupportedParaInBin.Length < 8)
                                {
                                    int zr = 8 - SupportedParaInBin.Length;
                                    for (int r = 0; r < zr; r++)
                                    {
                                        SupportedParaInBin = "0" + SupportedParaInBin;
                                    }
                                }
                                string SupportedParaInBin1 = Convert.ToString(Convert.ToInt16(pay.Substring(0, 2), 16), 2);

                                string allst = SupportedParaInBin;
                                string myhex = Convert.ToString(Convert.ToInt32(allst, 2), 16);
                                Int32 ftday1 = (Int32.Parse(myhex, NumberStyles.HexNumber));

                                payload = ftday1;

                                Array.Resize(ref rcvArray, rcvArray.Length + 3);

                                rcvArray[rcvArray.Length - 3] = chckdata.Substring(chckdata.Length - 6, 2);
                                rcvArray[rcvArray.Length - 2] = chckdata.Substring(chckdata.Length - 4, 2);
                                rcvArray[rcvArray.Length - 1] = chckdata.Substring(chckdata.Length - 2, 2);
                                realdata = true;

                            }
                            if (realdata == true && rcvArray1.Length == payload + 8)
                            {
                                dwnldsuccess = true;


                            }

                        }
                    }

                }
                catch (SocketException o)
                {

                    attemp++;
                    dwnldsuccess = false;


                    newline = true;

                    checkcosem = false;

                }

                // }
                if (dwnldsuccess == true)
                {

                    byte[] bytesa = new byte[rcvArray1.Length];

                    byte cm = 1;

                    if (rcvArray1.Length != 0 && dwnldsuccess == true)
                    {

                        newline = true;

                        checkcosem = true;

                        newline = true;

                        int bytes1 = rcvArray1.Length;
                        StrInTextBox = "";

                        string[] comBuffer1 = new string[bytes1];

                        Array.Copy(rcvArray1, comBuffer1, rcvArray1.Length);


                        string daat = rcvArray1[13] + rcvArray1[14] + rcvArray1[15] + rcvArray1[16];
                        uint num = uint.Parse(daat, System.Globalization.NumberStyles.AllowHexSpecifier);
                        Invcounter = num;

                        invcuntr = true;
                        TCPCOMMUNICATION = true;
                        NoIPV6di();
                    }

                }
            }
            catch (Exception o)
            {
                MessageBox.Show("Connection not established..");
            }
        }
        bool TCPCOMMUNICATION = false; bool checkcosem;
        bool net = false;
        Double Xseconds;
        string connectiontype = "";
        bool success = false;
        IPAddress ipa;
        IPEndPoint ipeh;
        string cmdch;
        string asspas;
        string bytetype;
        //  string soadd1;
        //  string cliadd1;
        bool newline, block;
        string StrInTextBox = "";
        string classid;
        string[] att1 = new string[0];
        string class1;
        string ver;
        string att;
        string obs;
        string[] MasterArray = new string[0];
        Int32 desadd = 1;
        Int32 soradd = 1;
        Int32 noofobisis;
        string soadd1;
        string cliadd1;
        string check;
        string bytee; bool stopch = false;
        private void WaitNSeconds(int segundos)
        {
            if (stopch == false)
            {
                if (segundos < 1) return;
                //  DateTime _desired = DateTime.Now.AddSeconds(segundos);
                DateTime _desired = DateTime.Now.AddMilliseconds(segundos); ;
                while (DateTime.Now < _desired)
                {
                    System.Windows.Forms.Application.DoEvents();
                }
            }
        }
        UInt32 mt1, mt2, mt3, mt4;
        bool auto;
        UInt32 automt;
        int p;
        string[] arr2 = new string[0];
        bool t;
        int hhtminute, hhthour, hhtDate, hhtMonth, hhtYear, hhtsecond, hhtYearf1, hhtYearf2;//, attempt = 0;E:\soft\AEW\calibration\calibration\Form1.cs
        string hhthour1, hhtDate1, hhtMonth1, hhtYear1, hhtYear11, hhtsecond1;
        int hhtminute2, hhthour2, hhtDate2, hhtMonth2, hhtYear2, hhtsecond2;
        string hhtminutes1;
        int rcv_byte;
        bool time;
        public void NoIPV6di()
        {
            Int32 dl = 1;

            WaitNSeconds(dl);
            string[] rcvArray1 = new string[0];
            int attemp = 0;
            bool dwnldsuccess = false, realdata = false;
            string chckdata = "";
            byte checksum = 0;
            string ch;
            byte[] gncmd = new byte[0];

            gncmd = new byte[] { 0x00, 0x01, 0x00, 0x10, 0x00, 0x01, 0x00, 0x05, 0x62, 0x03, 0x80, 0x01, 0x00 };

            string[] rcvArray = new string[0];

            int payload = 0;
            connection.Send(gncmd);

            newline = true;

            newline = true;
            int bytes = gncmd.Length;

            byte[] comBuffer = new byte[bytes];


            Array.Copy(gncmd, comBuffer, gncmd.Length);


            connection.ReceiveTimeout = 5000;

            try
            {

                int hh = connection.Receive(recivbuf);
                if (recivbuf.Length != 0)
                {
                    for (int i = 0; i < hh; i++)
                    {
                        string data = int.Parse(recivbuf[i].ToString()).ToString("X");

                        if (data.Length == 1)
                            data = "0" + data;
                        Array.Resize(ref rcvArray1, rcvArray1.Length + 1);
                        rcvArray1[rcvArray1.Length - 1] = data;
                        chckdata = chckdata + data;
                        if (realdata && rcvArray.Length == 3 && data == "FF")
                        {
                            rcvArray = new string[0];
                            chckdata = "";
                            realdata = false;
                        }

                        if (realdata)
                        {
                            Array.Resize(ref rcvArray, rcvArray.Length + 1);
                            rcvArray[rcvArray.Length - 1] = data;
                        }
                        else if (chckdata.Length == 16 && chckdata.Contains("00010001001000"))
                        {
                            string pay = chckdata.Substring(12, 4);

                            Int32 ftday = (Int32.Parse(pay.Substring(2, 2), NumberStyles.HexNumber));
                            string SupportedParaInBin = Convert.ToString(Convert.ToInt16(pay.Substring(2, 2), 16), 2);
                            if (SupportedParaInBin.Length < 8)
                            {
                                int zr = 8 - SupportedParaInBin.Length;
                                for (int r = 0; r < zr; r++)
                                {
                                    SupportedParaInBin = "0" + SupportedParaInBin;
                                }
                            }
                            string SupportedParaInBin1 = Convert.ToString(Convert.ToInt16(pay.Substring(0, 2), 16), 2);

                            string allst = SupportedParaInBin;
                            string myhex = Convert.ToString(Convert.ToInt32(allst, 2), 16);
                            Int32 ftday1 = (Int32.Parse(myhex, NumberStyles.HexNumber));

                            payload = ftday1;

                            Array.Resize(ref rcvArray, rcvArray.Length + 3);

                            rcvArray[rcvArray.Length - 3] = chckdata.Substring(chckdata.Length - 6, 2);
                            rcvArray[rcvArray.Length - 2] = chckdata.Substring(chckdata.Length - 4, 2);
                            rcvArray[rcvArray.Length - 1] = chckdata.Substring(chckdata.Length - 2, 2);
                            realdata = true;

                        }
                        if (realdata == true && rcvArray1.Length == payload + 8)
                        {
                            dwnldsuccess = true;


                        }

                    }
                }

            }
            catch (SocketException o)
            {

                attemp++;
                dwnldsuccess = false;


                newline = true;
                StrInTextBox = "Received UA frame  - ..";


                checkcosem = false;
                // progressBar1.Value = 100;
            }

            // }
            if (dwnldsuccess == true)
            {

                byte[] bytesa = new byte[rcvArray1.Length];

                byte cm = 1;

                if (rcvArray1.Length != 0 && dwnldsuccess == true)
                {
                    // connect.Enabled = true;
                    newline = true;

                    checkcosem = true;
                    //   backgroundWorker2.ReportProgress(7);
                    newline = true;

                    int bytes1 = rcvArray1.Length;
                    StrInTextBox = "";

                    string[] comBuffer1 = new string[bytes1];

                    Array.Copy(rcvArray1, comBuffer1, rcvArray1.Length);

                    for (int r = 0; r < comBuffer1.Length; r++)
                    {
                        StrInTextBox = StrInTextBox + " " + comBuffer1[r];
                    }
                    StrInTextBox = Environment.NewLine + StrInTextBox;


                }


            }

        }
        string clidd;
        public void IPV6Invocationcounter()
        {
            string mode = "no";
            if (mode == "low")
            {
                clidd = "32";
                bytee = "1byte";
            }
            else if (mode == "no")
            {
                clidd = "16";
                bytee = "1byte";
            }
            else if (mode == "high")
            {
                clidd = "48";
                bytee = "1byte";
            }
            UInt64 chh = 01;
            string lid = "1";
            string pid = "17";
            UInt32 soadd = Convert.ToUInt32(lid);

            UInt32 doubbled = soadd << 1;
            chh = doubbled ^ chh;
            soadd1 = chh.ToString("X");
            if (soadd1.Length == 1)
            {
                soadd1 = "0" + soadd1;
            }
            chh = 01;
            UInt32 cliadd = Convert.ToUInt32(clidd);

            UInt32 doubbled1 = cliadd << 1;
            chh = doubbled1 ^ chh;
            cliadd1 = chh.ToString("X");
            //   NoIPV6SRNM();
            NOIPV6CSOEM();
            NoIPV6di();
            //  NoIPV6Invocationcounter();


        }
        public void desrpytnew(byte[] innn, byte[] bb, string dd)
        {
            try
            {
                Array.Clear(recivbuf, 0, recivbuf.Length);
                string[] rcvArray1 = new string[0];
                int attemp = 0;
                bool dwnldsuccess = false, realdata = false;
                string chckdata = "";
                byte checksum = 0;
                string ch;
                byte[] buffer = new byte[16];
                //  Invcounter = Convert.ToInt32(textBox1.Text);
                string hexValue = Invcounter.ToString("X");
                if (hexValue.Length < 8)
                {
                    int ln = 8 - hexValue.Length;
                    for (int y = 0; y < ln; y++)
                    {
                        hexValue = "0" + hexValue;
                    }
                }
                Invcounter++;
                // textBox1.Text = Invcounter.ToString();
                byte in1 = Convert.ToByte(hexValue.Substring(0, 2), 16);
                byte in2 = Convert.ToByte(hexValue.Substring(2, 2), 16);
                byte in3 = Convert.ToByte(hexValue.Substring(4, 2), 16);
                byte in4 = Convert.ToByte(hexValue.Substring(6, 2), 16);

                byte[] gncmd = new byte[] { 000, 001, 000, 048, 000, 001, 000, 050, 203, 48, 48, in1, in2, in3, in4 };




                string K = "5245535F556E69636173744173736330";

                string IV = "414C4C3132333435" + hexValue;//REN000

                string AAD = "305245535F556E69636173744173736330";

                IV = "52454E3030303030" + hexValue;//REN000
                K = hexek;
                AAD = "30" + hexek;
                string PT = "C301C1000F0000280000FF01010910" + dd;

                byte[] key1 = new byte[0];
                byte[] nonce = new byte[0];
                byte[] aad = new byte[0];
                byte[] ciphertext = new byte[0];
                byte[] tag = new byte[0];
                key1 = HexStringToByteArray(K);

                nonce = HexStringToByteArray(IV);
                aad = HexStringToByteArray(AAD);

                ciphertext = Encrypt(PT, key1, nonce, aad, out tag);
                string ctResult = ByteArrayToHexString(ciphertext);
                ctResult = ctResult.Substring(0, PT.Length);
                string tResult = ByteArrayToHexString(tag);



                for (int r = 0; r < ctResult.Length;)
                {
                    byte PASS111 = Convert.ToByte(ctResult.Substring(r, 2), 16);
                    Array.Resize(ref gncmd, gncmd.Length + 1);
                    gncmd[gncmd.Length - 1] = PASS111;
                    r = r + 2;

                }
                for (int r = 0; r < tResult.Length - 8;)
                {
                    byte PASS111 = Convert.ToByte(tResult.Substring(r, 2), 16);
                    Array.Resize(ref gncmd, gncmd.Length + 1);
                    gncmd[gncmd.Length - 1] = PASS111;
                    r = r + 2;

                }

                string[] rcvArray = new string[0];

                int payload = 0;
                StrInTextBox = "";
                newline = true;

                if (StrInTextBox == "Sending I - COSEMOpenRequest...")
                {


                }

                connection.Send(gncmd);
                newline = true;
                int bytes = gncmd.Length;

                byte[] comBuffer = new byte[bytes];

                Array.Copy(gncmd, comBuffer, gncmd.Length);


                connection.ReceiveTimeout = 10000;
                //   while (true)
                // {
                try
                {
                    int hh = connection.Receive(recivbuf);

                    if (recivbuf.Length != 0)
                    {
                        for (int i = 0; i <= hh; i++)
                        {
                            string data = int.Parse(recivbuf[i].ToString()).ToString("X");

                            if (data.Length == 1)
                                data = "0" + data;
                            Array.Resize(ref rcvArray1, rcvArray1.Length + 1);
                            rcvArray1[rcvArray1.Length - 1] = data;
                            chckdata = chckdata + data;
                            if (realdata && rcvArray.Length == 3 && data == "FF")
                            {
                                rcvArray = new string[0];
                                chckdata = "";
                                realdata = false;
                            }


                            if (realdata)
                            {
                                Array.Resize(ref rcvArray, rcvArray.Length + 1);
                                rcvArray[rcvArray.Length - 1] = data;
                            }
                            else if (chckdata.Length == 16 && chckdata.Contains("00010001003000"))
                            {
                                string pay = chckdata.Substring(12, 4);

                                Int32 ftday = (Int32.Parse(pay.Substring(2, 2), NumberStyles.HexNumber));
                                string SupportedParaInBin = Convert.ToString(Convert.ToInt16(pay.Substring(2, 2), 16), 2);
                                if (SupportedParaInBin.Length < 8)
                                {
                                    int zr = 8 - SupportedParaInBin.Length;
                                    for (int r = 0; r < zr; r++)
                                    {
                                        SupportedParaInBin = "0" + SupportedParaInBin;
                                    }
                                }
                                string SupportedParaInBin1 = Convert.ToString(Convert.ToInt16(pay.Substring(0, 2), 16), 2);

                                string allst = SupportedParaInBin;
                                string myhex = Convert.ToString(Convert.ToInt32(allst, 2), 16);
                                Int32 ftday1 = (Int32.Parse(myhex, NumberStyles.HexNumber));

                                payload = ftday1;

                                realdata = true;


                            }
                            if (realdata == true && rcvArray1.Length == payload + 8)
                            {
                                dwnldsuccess = true;

                                break;
                            }

                        }
                    }

                }
                catch (TimeoutException o)
                {
                    attemp++;
                    dwnldsuccess = false;
                    StrInTextBox = "";
                    newline = true;

                }

                //  }
                if (dwnldsuccess == true)
                {

                    byte[] bytesa = new byte[rcvArray1.Length];
                    for (int i = 0; i < rcvArray1.Length; i++)
                    {
                        bytesa[i] = (byte)Int32.Parse(rcvArray1[i], System.Globalization.NumberStyles.HexNumber);
                    }

                    int g = 3;

                    string SupportedParaInBin = Convert.ToString(Convert.ToInt32(rcvArray1[g], 16), 2);
                    while (SupportedParaInBin.Length < 8)
                        SupportedParaInBin = "0" + SupportedParaInBin;
                    if (SupportedParaInBin.Substring(SupportedParaInBin.Length - 1, 1) == "0")
                    {
                        desadd = desadd + 1;
                        SupportedParaInBin = Convert.ToString(Convert.ToInt32(rcvArray1[g + 1], 16), 2);
                        while (SupportedParaInBin.Length < 8)
                            SupportedParaInBin = "0" + SupportedParaInBin;
                        if (SupportedParaInBin.Substring(SupportedParaInBin.Length - 1, 1) == "0")
                        {
                            desadd = desadd + 1;
                            SupportedParaInBin = Convert.ToString(Convert.ToInt32(rcvArray1[g + 2], 16), 2);
                            while (SupportedParaInBin.Length < 8)
                                SupportedParaInBin = "0" + SupportedParaInBin;
                            if (SupportedParaInBin.Substring(SupportedParaInBin.Length - 1, 1) == "0")
                            {
                                desadd = desadd + 1;
                                SupportedParaInBin = Convert.ToString(Convert.ToInt32(rcvArray1[g + 3], 16), 2);
                                while (SupportedParaInBin.Length < 8)
                                    SupportedParaInBin = "0" + SupportedParaInBin;
                                if (SupportedParaInBin.Substring(SupportedParaInBin.Length - 1, 1) == "0")
                                {
                                    desadd = desadd + 1;
                                }
                                else
                                {
                                    SupportedParaInBin = Convert.ToString(Convert.ToInt32(rcvArray1[g + 4], 16), 2);
                                    while (SupportedParaInBin.Length < 8)
                                        SupportedParaInBin = "0" + SupportedParaInBin;

                                }
                            }
                        }
                        else
                        {

                        }

                    }
                    else
                    {
                        SupportedParaInBin = Convert.ToString(Convert.ToInt32(rcvArray1[g + 1], 16), 2);
                        while (SupportedParaInBin.Length < 8)
                            SupportedParaInBin = "0" + SupportedParaInBin;
                        if (SupportedParaInBin.Substring(SupportedParaInBin.Length - 1, 1) == "0")
                        {
                            soradd = soradd + 1;
                            SupportedParaInBin = Convert.ToString(Convert.ToInt32(rcvArray1[g + 2], 16), 2);
                            while (SupportedParaInBin.Length < 8)
                                SupportedParaInBin = "0" + SupportedParaInBin;
                            if (SupportedParaInBin.Substring(SupportedParaInBin.Length - 1, 1) == "0")
                            {
                                soradd = soradd + 1;
                                SupportedParaInBin = Convert.ToString(Convert.ToInt32(rcvArray1[g + 3], 16), 2);
                                while (SupportedParaInBin.Length < 8)
                                    SupportedParaInBin = "0" + SupportedParaInBin;
                                if (SupportedParaInBin.Substring(SupportedParaInBin.Length - 1, 1) == "0")
                                {
                                    soradd = soradd + 1;
                                    SupportedParaInBin = Convert.ToString(Convert.ToInt32(rcvArray1[g + 4], 16), 2);
                                    while (SupportedParaInBin.Length < 8)
                                        SupportedParaInBin = "0" + SupportedParaInBin;
                                }
                            }
                        }
                    }

                    if (bytesa[6].ToString("X") == rcvArray1[6] && bytesa[7].ToString("X") == rcvArray1[7] && bytesa[bytesa.Length - 3].ToString("X") == rcvArray1[rcvArray1.Length - 3] && bytesa[bytesa.Length - 2].ToString("X") == rcvArray1[rcvArray1.Length - 2])
                    {

                    }
                    else
                    {

                    }
                    // }
                    if (rcvArray1.Length != 0 && dwnldsuccess == true)
                    {
                        StrInTextBox = "";
                        newline = true;

                        if (StrInTextBox == "Received UA frame  - ...(OK)")
                        {



                        }



                        newline = true;

                        int bytes1 = rcvArray1.Length;
                        StrInTextBox = "";

                        string[] comBuffer1 = new string[bytes1];

                        Array.Copy(rcvArray1, comBuffer1, rcvArray1.Length);

                        for (int r = 0; r < comBuffer1.Length; r++)
                        {
                            StrInTextBox = StrInTextBox + " " + comBuffer1[r];
                        }

                        if (rcvArray1[8] == "D8")
                        {
                            aseass = false;
                        }
                        if (rcvArray1[8] != "D8")
                        {
                            aseass = true;
                        }

                        string passch = "";

                        for (int u = 0; u < buffer.Length; u++)
                        {
                            passch = passch + buffer[u];
                        }
                    }

                }
            }
            catch (Exception o)
            {

            }

        }
        string chckdata = ""; byte atbyte;
        //public void tcpcomm()
        //{
        //    aseass = false;
        //    bool dwnldsuccess = false, realdata = false;
        //    chckdata = "";
        //    byte[] gncmd = new byte[0];
        //    string[] rcvArray1 = new string[0];
        //    string[] rcvArray = new string[0];
        //    check = "high";
        //    Int32 payload = 0;
        //    try
        //    {
        //        //Int32 dl = 2000;
        //        //IPV6Invocationcounter();
        //        //    WaitNSeconds(dl);
        //        CSOEMTCP();
        //        if (attempt != 0 && attempt <= 3)
        //        {
        //            //    Invcounter = 85;
        //            CSOEMTCP();
        //        }
        //        if (aseass == true)
        //        {
        //            Int32 dll = 1000;

        //            WaitNSeconds(dll);
        //            hexValue = Invcounter.ToString("X");
        //            if (hexValue.Length < 8)
        //            {
        //                int ln = 8 - hexValue.Length;
        //                for (int y = 0; y < ln; y++)
        //                {
        //                    hexValue = "0" + hexValue;
        //                }
        //            }
        //            Invcounter++;

        //            byte in1 = Convert.ToByte(hexValue.Substring(0, 2), 16);
        //            byte in2 = Convert.ToByte(hexValue.Substring(2, 2), 16);
        //            byte in3 = Convert.ToByte(hexValue.Substring(4, 2), 16);
        //            byte in4 = Convert.ToByte(hexValue.Substring(6, 2), 16);
        //            gncmd = new byte[] { 0x00, 0x01, 0x00, 0x30, 0x00, 0x01, 0x00, 0x20, 0xC9, 0x1E, 0x30, in1, in2, in3, in4 };
        //            // nochirphgncmd = new byte[] { 0x00, 0x01, 0x00, 0x20, 0x00, 0x01, 0x00, 0x14, 0xC8, 0x12, 0x20, in1, in2, in3, in4 };

        //            Chilkat.Global glob = new Chilkat.Global();
        //            bool success1 = glob.UnlockBundle("Anything for 30-day trial");
        //            if (success1 != true)
        //            {
        //                //Debug.WriteLine(glob.LastErrorText);
        //                //return;
        //            }

        //            int status = glob.UnlockStatus;


        //            Chilkat.Crypt2 crypt = new Chilkat.Crypt2();
        //            // Set the encryption algorithm to "AES"	
        //            crypt.CryptAlgorithm = "aes";
        //            // Indicate that the Galois/Counter Mode (GCM) should be used:
        //            crypt.CipherMode = "gcm";
        //            // KeyLength may be 128, 192, 256
        //            crypt.KeyLength = 128;
        //            // This is the 128-bit AES secret key (in hex format)
        //            string K = "5245535F556E69636173744173736330";

        //            string IV = "414C4C3132333435" + hexValue;//REN000

        //            string AAD = "305245535F556E69636173744173736330";
        //            IV = "52454E3030303030" + hexValue;//REN000
        //            K = hexek;
        //            AAD = "30" + hexek;
        //            string PT = "";

        //            if (setting == "meter mode")
        //            {
        //                if (checkBox4.Checked)
        //                {


        //                    PT = "C101C1000100005E6013FF02001100";
        //                }
        //                else
        //                {
        //                    PT = "C101C1000100005E6013FF02001101";
        //                }
        //            }
        //            else if (setting == "Payment Mode")
        //            {
        //                if (checkBox4.Checked)
        //                {
        //                    PT = "C101C1000100005E6014FF02001101";
        //                }
        //                else
        //                {

        //                    PT = "C101C1000100005E6014FF02001100";
        //                }
        //            }
        //            else if (setting == "DIP")
        //            {

        //                if (comboBox4.SelectedIndex == 0)
        //                {

        //                    PT = "C101C100010100000800FF0200120384";

        //                }

        //                else if (comboBox4.SelectedIndex == 1)
        //                {

        //                    PT = "C101C100010100000800FF0200120708";

        //                }
        //                else if (comboBox4.SelectedIndex == 2)
        //                {

        //                    PT = "C101C100010100000800FF0200120A8C";

        //                }
        //                else if (comboBox4.SelectedIndex == 3)
        //                {

        //                    PT = "C101C100010100000800FF0200120E10";

        //                }
        //            }
        //            else if (setting == "PCP")
        //            {

        //                if (comboBox4.SelectedIndex == 0)
        //                {

        //                    PT = "C101C100010100000804FF0200120384";

        //                }
        //                else if (comboBox4.SelectedIndex == 1)
        //                {

        //                    PT = "C101C100010100000804FF0200120708";

        //                }
        //                //else if (comboBox4.SelectedIndex == 2)
        //                //{

        //                //    PT = "C101C100010100000804FF0200120A8C";

        //                //}
        //                else if (comboBox4.SelectedIndex == 2)
        //                {

        //                    PT = "C101C100010100000804FF0200120E10";
        //                }



        //            }
        //            else if (setting == "relay mode")
        //            {
        //                if (checkBox4.Checked == true)
        //                {
        //                    PT = "C301C10046000060030AFF02010F00";
        //                }
        //                else if (checkBox8.Checked == true)
        //                {
        //                    PT = "C301C10046000060030AFF01010F00";
        //                }
        //                else if (checkBox9.Checked == true)
        //                {
        //                    string state = comboBox13.SelectedItem.ToString();
        //                    if (state.Length == 1)
        //                    {
        //                        state = "0" + state;
        //                    }
        //                    PT = "C101C10046000060030AFF040016" + state;
        //                }
        //            }
        //            else if (setting == "key")
        //            {
        //                if (checkBox4.Checked)
        //                {
        //                    Int32 at = 7;
        //                    string clid = "15";
        //                    string gg = at.ToString();

        //                    atbyte = (byte)(Int32.Parse(gg, NumberStyles.HexNumber));
        //                    string ss = int.Parse(clid).ToString("X");
        //                    byte clsv = (byte)(Int32.Parse(ss, NumberStyles.HexNumber));

        //                    string val = "0.0.40.0.2.255";
        //                    int ind = val.IndexOf(".");

        //                    string s = int.Parse(val.Substring(0, ind)).ToString("X");
        //                    byte obs = (byte)(int.Parse(s, NumberStyles.HexNumber));

        //                    val = val.Remove(0, ind + 1);
        //                    int ind1 = val.IndexOf(".");
        //                    string s1 = int.Parse(val.Substring(0, ind1)).ToString("X");
        //                    byte obs1 = (byte)(int.Parse(s1, NumberStyles.HexNumber));

        //                    val = val.Remove(0, ind1 + 1);
        //                    int ind2 = val.IndexOf(".");
        //                    string s2 = int.Parse(val.Substring(0, ind2)).ToString("X");
        //                    byte obs2 = (byte)(int.Parse(s2, NumberStyles.HexNumber));

        //                    val = val.Remove(0, ind2 + 1);
        //                    int ind3 = val.IndexOf(".");
        //                    string s3 = int.Parse(val.Substring(0, ind3)).ToString("X");
        //                    byte obs3 = (byte)(int.Parse(s3, NumberStyles.HexNumber));

        //                    val = val.Remove(0, ind3 + 1);
        //                    int ind4 = val.IndexOf(".");
        //                    string s4 = int.Parse(val.Substring(0, ind4)).ToString("X");
        //                    byte obs4 = (byte)(int.Parse(s4, NumberStyles.HexNumber));

        //                    val = val.Remove(0, ind4 + 1);
        //                    string s5 = int.Parse(val.Substring(0, val.Length)).ToString("X");
        //                    byte obs5 = (byte)(int.Parse(s5, NumberStyles.HexNumber));



        //                    string ob, ob1, ob2, ob3, ob4, ob5, attt = "";
        //                    if (obs.ToString("X").Length == 1)
        //                    {
        //                        ob = "0" + obs.ToString("X");
        //                    }
        //                    else
        //                    {
        //                        ob = obs.ToString("X");
        //                    }
        //                    if (obs1.ToString("X").Length == 1)
        //                    {
        //                        ob1 = "0" + obs1.ToString("X");
        //                    }
        //                    else
        //                    {
        //                        ob1 = obs1.ToString("X");
        //                    }
        //                    if (obs2.ToString("X").Length == 1)
        //                    {
        //                        ob2 = "0" + obs2.ToString("X");
        //                    }
        //                    else
        //                    {
        //                        ob2 = obs2.ToString("X");
        //                    }
        //                    if (obs3.ToString("X").Length == 1)
        //                    {
        //                        ob3 = "0" + obs3.ToString("X");
        //                    }
        //                    else
        //                    {
        //                        ob3 = obs3.ToString("X");
        //                    }
        //                    if (obs4.ToString("X").Length == 1)
        //                    {
        //                        ob4 = "0" + obs4.ToString("X");
        //                    }
        //                    else
        //                    {
        //                        ob4 = obs4.ToString("X");
        //                    }
        //                    if (obs5.ToString("X").Length == 1)
        //                    {
        //                        ob5 = "0" + obs5.ToString("X");
        //                    }
        //                    else
        //                    {
        //                        ob5 = obs5.ToString("X");
        //                    }
        //                    if (atbyte.ToString("X").Length == 1)
        //                    {
        //                        attt = "0" + atbyte.ToString("X");
        //                    }
        //                    else
        //                    {
        //                        attt = atbyte.ToString("X");
        //                    }
        //                    string PAS = textBox3.Text;

        //                    string PASS1 = (Convert.ToByte(Convert.ToChar(textBox3.Text.Substring(0, 1)))).ToString("X");
        //                    if (PASS1.Length == 1)
        //                    {
        //                        PASS1 = "0" + PASS1;
        //                    }
        //                    string PASS2 = (Convert.ToByte(Convert.ToChar(textBox3.Text.Substring(1, 1)))).ToString("X");
        //                    if (PASS2.Length == 1)
        //                    {
        //                        PASS2 = "0" + PASS2;
        //                    }
        //                    string PASS3 = (Convert.ToByte(Convert.ToChar(textBox3.Text.Substring(2, 1)))).ToString("X");
        //                    if (PASS3.Length == 1)
        //                    {
        //                        PASS3 = "0" + PASS3;
        //                    }
        //                    string PASS4 = (Convert.ToByte(Convert.ToChar(textBox3.Text.Substring(3, 1)))).ToString("X");
        //                    if (PASS4.Length == 1)
        //                    {
        //                        PASS4 = "0" + PASS4;
        //                    }
        //                    string PASS5 = (Convert.ToByte(Convert.ToChar(textBox3.Text.Substring(4, 1)))).ToString("X");
        //                    if (PASS5.Length == 1)
        //                    {
        //                        PASS5 = "0" + PASS5;
        //                    }
        //                    string PASS6 = (Convert.ToByte(Convert.ToChar(textBox3.Text.Substring(5, 1)))).ToString("X");
        //                    if (PASS6.Length == 1)
        //                    {
        //                        PASS6 = "0" + PASS6;
        //                    }
        //                    string PASS7 = (Convert.ToByte(Convert.ToChar(textBox3.Text.Substring(6, 1)))).ToString("X");
        //                    if (PASS7.Length == 1)
        //                    {
        //                        PASS7 = "0" + PASS7;
        //                    }
        //                    string PASS8 = (Convert.ToByte(Convert.ToChar(textBox3.Text.Substring(7, 1)))).ToString("X");
        //                    if (PASS8.Length == 1)
        //                    {
        //                        PASS8 = "0" + PASS8;
        //                    }
        //                    PT = "C101C1000F" + ob + ob1 + ob2 + ob3 + ob4 + ob5 + attt + "000908" + PASS1 + PASS2 + PASS3 + PASS4 + PASS5 + PASS6 + PASS7 + PASS8;



        //                }
        //                if (checkBox8.Checked)
        //                {
        //                    Int32 at = 2;
        //                    string clid = "15";
        //                    string gg = at.ToString();

        //                    atbyte = (byte)(Int32.Parse(gg, NumberStyles.HexNumber));
        //                    string ss = int.Parse(clid).ToString("X");
        //                    byte clsv = (byte)(Int32.Parse(ss, NumberStyles.HexNumber));

        //                    string val = "0.0.40.0.3.255";
        //                    int ind = val.IndexOf(".");

        //                    string s = int.Parse(val.Substring(0, ind)).ToString("X");
        //                    byte obs = (byte)(int.Parse(s, NumberStyles.HexNumber));

        //                    val = val.Remove(0, ind + 1);
        //                    int ind1 = val.IndexOf(".");
        //                    string s1 = int.Parse(val.Substring(0, ind1)).ToString("X");
        //                    byte obs1 = (byte)(int.Parse(s1, NumberStyles.HexNumber));

        //                    val = val.Remove(0, ind1 + 1);
        //                    int ind2 = val.IndexOf(".");
        //                    string s2 = int.Parse(val.Substring(0, ind2)).ToString("X");
        //                    byte obs2 = (byte)(int.Parse(s2, NumberStyles.HexNumber));

        //                    val = val.Remove(0, ind2 + 1);
        //                    int ind3 = val.IndexOf(".");
        //                    string s3 = int.Parse(val.Substring(0, ind3)).ToString("X");
        //                    byte obs3 = (byte)(int.Parse(s3, NumberStyles.HexNumber));

        //                    val = val.Remove(0, ind3 + 1);
        //                    int ind4 = val.IndexOf(".");
        //                    string s4 = int.Parse(val.Substring(0, ind4)).ToString("X");
        //                    byte obs4 = (byte)(int.Parse(s4, NumberStyles.HexNumber));

        //                    val = val.Remove(0, ind4 + 1);
        //                    string s5 = int.Parse(val.Substring(0, val.Length)).ToString("X");
        //                    byte obs5 = (byte)(int.Parse(s5, NumberStyles.HexNumber));



        //                    string ob, ob1, ob2, ob3, ob4, ob5, attt = "";
        //                    if (obs.ToString("X").Length == 1)
        //                    {
        //                        ob = "0" + obs.ToString("X");
        //                    }
        //                    else
        //                    {
        //                        ob = obs.ToString("X");
        //                    }
        //                    if (obs1.ToString("X").Length == 1)
        //                    {
        //                        ob1 = "0" + obs1.ToString("X");
        //                    }
        //                    else
        //                    {
        //                        ob1 = obs1.ToString("X");
        //                    }
        //                    if (obs2.ToString("X").Length == 1)
        //                    {
        //                        ob2 = "0" + obs2.ToString("X");
        //                    }
        //                    else
        //                    {
        //                        ob2 = obs2.ToString("X");
        //                    }
        //                    if (obs3.ToString("X").Length == 1)
        //                    {
        //                        ob3 = "0" + obs3.ToString("X");
        //                    }
        //                    else
        //                    {
        //                        ob3 = obs3.ToString("X");
        //                    }
        //                    if (obs4.ToString("X").Length == 1)
        //                    {
        //                        ob4 = "0" + obs4.ToString("X");
        //                    }
        //                    else
        //                    {
        //                        ob4 = obs4.ToString("X");
        //                    }
        //                    if (obs5.ToString("X").Length == 1)
        //                    {
        //                        ob5 = "0" + obs5.ToString("X");
        //                    }
        //                    else
        //                    {
        //                        ob5 = obs5.ToString("X");
        //                    }
        //                    if (atbyte.ToString("X").Length == 1)
        //                    {
        //                        attt = "0" + atbyte.ToString("X");
        //                    }
        //                    else
        //                    {
        //                        attt = atbyte.ToString("X");
        //                    }
        //                    string PAS = textBox3.Text;

        //                    string PASS1 = (Convert.ToByte(Convert.ToChar(textBox3.Text.Substring(0, 1)))).ToString("X");
        //                    if (PASS1.Length == 1)
        //                    {
        //                        PASS1 = "0" + PASS1;
        //                    }
        //                    string PASS2 = (Convert.ToByte(Convert.ToChar(textBox3.Text.Substring(1, 1)))).ToString("X");
        //                    if (PASS2.Length == 1)
        //                    {
        //                        PASS2 = "0" + PASS2;
        //                    }
        //                    string PASS3 = (Convert.ToByte(Convert.ToChar(textBox3.Text.Substring(2, 1)))).ToString("X");
        //                    if (PASS3.Length == 1)
        //                    {
        //                        PASS3 = "0" + PASS3;
        //                    }
        //                    string PASS4 = (Convert.ToByte(Convert.ToChar(textBox3.Text.Substring(3, 1)))).ToString("X");
        //                    if (PASS4.Length == 1)
        //                    {
        //                        PASS4 = "0" + PASS4;
        //                    }
        //                    string PASS5 = (Convert.ToByte(Convert.ToChar(textBox3.Text.Substring(4, 1)))).ToString("X");
        //                    if (PASS5.Length == 1)
        //                    {
        //                        PASS5 = "0" + PASS5;
        //                    }
        //                    string PASS6 = (Convert.ToByte(Convert.ToChar(textBox3.Text.Substring(5, 1)))).ToString("X");
        //                    if (PASS6.Length == 1)
        //                    {
        //                        PASS6 = "0" + PASS6;
        //                    }
        //                    string PASS7 = (Convert.ToByte(Convert.ToChar(textBox3.Text.Substring(6, 1)))).ToString("X");
        //                    if (PASS7.Length == 1)
        //                    {
        //                        PASS7 = "0" + PASS7;
        //                    }
        //                    string PASS8 = (Convert.ToByte(Convert.ToChar(textBox3.Text.Substring(7, 1)))).ToString("X");
        //                    if (PASS8.Length == 1)
        //                    {
        //                        PASS8 = "0" + PASS8;
        //                    }
        //                    string PASS9 = (Convert.ToByte(Convert.ToChar(textBox3.Text.Substring(8, 1)))).ToString("X");
        //                    if (PASS9.Length == 1)
        //                    {
        //                        PASS9 = "0" + PASS9;
        //                    }
        //                    string PASS10 = (Convert.ToByte(Convert.ToChar(textBox3.Text.Substring(9, 1)))).ToString("X");
        //                    if (PASS10.Length == 1)
        //                    {
        //                        PASS10 = "0" + PASS10;
        //                    }
        //                    string PASS11 = (Convert.ToByte(Convert.ToChar(textBox3.Text.Substring(10, 1)))).ToString("X");
        //                    if (PASS11.Length == 1)
        //                    {
        //                        PASS11 = "0" + PASS11;
        //                    }
        //                    string PASS12 = (Convert.ToByte(Convert.ToChar(textBox3.Text.Substring(11, 1)))).ToString("X");
        //                    if (PASS12.Length == 1)
        //                    {
        //                        PASS12 = "0" + PASS12;
        //                    }
        //                    string PASS13 = (Convert.ToByte(Convert.ToChar(textBox3.Text.Substring(12, 1)))).ToString("X");
        //                    if (PASS13.Length == 1)
        //                    {
        //                        PASS13 = "0" + PASS13;
        //                    }
        //                    string PASS14 = (Convert.ToByte(Convert.ToChar(textBox3.Text.Substring(13, 1)))).ToString("X");
        //                    if (PASS14.Length == 1)
        //                    {
        //                        PASS14 = "0" + PASS14;
        //                    }
        //                    string PASS15 = (Convert.ToByte(Convert.ToChar(textBox3.Text.Substring(14, 1)))).ToString("X");
        //                    if (PASS15.Length == 1)
        //                    {
        //                        PASS15 = "0" + PASS15;
        //                    }
        //                    string PASS16 = (Convert.ToByte(Convert.ToChar(textBox3.Text.Substring(15, 1)))).ToString("X");
        //                    if (PASS16.Length == 1)
        //                    {
        //                        PASS16 = "0" + PASS16;
        //                    }
        //                    PT = "C301C1000F" + ob + ob1 + ob2 + ob3 + ob4 + ob5 + attt + "010910" + PASS1 + PASS2 + PASS3 + PASS4 + PASS5 + PASS6 + PASS7 + PASS8 + PASS9 + PASS10 + PASS11 + PASS12 + PASS13 + PASS14 + PASS15 + PASS16;

        //                }
        //                if (checkBox9.Checked)
        //                {
        //                    Int32 at = 2;
        //                    string clid = "15";
        //                    string gg = at.ToString();

        //                    atbyte = (byte)(Int32.Parse(gg, NumberStyles.HexNumber));
        //                    string ss = int.Parse(clid).ToString("X");
        //                    byte clsv = (byte)(Int32.Parse(ss, NumberStyles.HexNumber));

        //                    string val = "0.0.40.0.5.255";
        //                    int ind = val.IndexOf(".");

        //                    string s = int.Parse(val.Substring(0, ind)).ToString("X");
        //                    byte obs = (byte)(int.Parse(s, NumberStyles.HexNumber));

        //                    val = val.Remove(0, ind + 1);
        //                    int ind1 = val.IndexOf(".");
        //                    string s1 = int.Parse(val.Substring(0, ind1)).ToString("X");
        //                    byte obs1 = (byte)(int.Parse(s1, NumberStyles.HexNumber));

        //                    val = val.Remove(0, ind1 + 1);
        //                    int ind2 = val.IndexOf(".");
        //                    string s2 = int.Parse(val.Substring(0, ind2)).ToString("X");
        //                    byte obs2 = (byte)(int.Parse(s2, NumberStyles.HexNumber));

        //                    val = val.Remove(0, ind2 + 1);
        //                    int ind3 = val.IndexOf(".");
        //                    string s3 = int.Parse(val.Substring(0, ind3)).ToString("X");
        //                    byte obs3 = (byte)(int.Parse(s3, NumberStyles.HexNumber));

        //                    val = val.Remove(0, ind3 + 1);
        //                    int ind4 = val.IndexOf(".");
        //                    string s4 = int.Parse(val.Substring(0, ind4)).ToString("X");
        //                    byte obs4 = (byte)(int.Parse(s4, NumberStyles.HexNumber));

        //                    val = val.Remove(0, ind4 + 1);
        //                    string s5 = int.Parse(val.Substring(0, val.Length)).ToString("X");
        //                    byte obs5 = (byte)(int.Parse(s5, NumberStyles.HexNumber));



        //                    string ob, ob1, ob2, ob3, ob4, ob5, attt = "";
        //                    if (obs.ToString("X").Length == 1)
        //                    {
        //                        ob = "0" + obs.ToString("X");
        //                    }
        //                    else
        //                    {
        //                        ob = obs.ToString("X");
        //                    }
        //                    if (obs1.ToString("X").Length == 1)
        //                    {
        //                        ob1 = "0" + obs1.ToString("X");
        //                    }
        //                    else
        //                    {
        //                        ob1 = obs1.ToString("X");
        //                    }
        //                    if (obs2.ToString("X").Length == 1)
        //                    {
        //                        ob2 = "0" + obs2.ToString("X");
        //                    }
        //                    else
        //                    {
        //                        ob2 = obs2.ToString("X");
        //                    }
        //                    if (obs3.ToString("X").Length == 1)
        //                    {
        //                        ob3 = "0" + obs3.ToString("X");
        //                    }
        //                    else
        //                    {
        //                        ob3 = obs3.ToString("X");
        //                    }
        //                    if (obs4.ToString("X").Length == 1)
        //                    {
        //                        ob4 = "0" + obs4.ToString("X");
        //                    }
        //                    else
        //                    {
        //                        ob4 = obs4.ToString("X");
        //                    }
        //                    if (obs5.ToString("X").Length == 1)
        //                    {
        //                        ob5 = "0" + obs5.ToString("X");
        //                    }
        //                    else
        //                    {
        //                        ob5 = obs5.ToString("X");
        //                    }
        //                    if (atbyte.ToString("X").Length == 1)
        //                    {
        //                        attt = "0" + atbyte.ToString("X");
        //                    }
        //                    else
        //                    {
        //                        attt = atbyte.ToString("X");
        //                    }
        //                    string PAS = textBox3.Text;

        //                    string PASS1 = (Convert.ToByte(Convert.ToChar(textBox3.Text.Substring(0, 1)))).ToString("X");
        //                    if (PASS1.Length == 1)
        //                    {
        //                        PASS1 = "0" + PASS1;
        //                    }
        //                    string PASS2 = (Convert.ToByte(Convert.ToChar(textBox3.Text.Substring(1, 1)))).ToString("X");
        //                    if (PASS2.Length == 1)
        //                    {
        //                        PASS2 = "0" + PASS2;
        //                    }
        //                    string PASS3 = (Convert.ToByte(Convert.ToChar(textBox3.Text.Substring(2, 1)))).ToString("X");
        //                    if (PASS3.Length == 1)
        //                    {
        //                        PASS3 = "0" + PASS3;
        //                    }
        //                    string PASS4 = (Convert.ToByte(Convert.ToChar(textBox3.Text.Substring(3, 1)))).ToString("X");
        //                    if (PASS4.Length == 1)
        //                    {
        //                        PASS4 = "0" + PASS4;
        //                    }
        //                    string PASS5 = (Convert.ToByte(Convert.ToChar(textBox3.Text.Substring(4, 1)))).ToString("X");
        //                    if (PASS5.Length == 1)
        //                    {
        //                        PASS5 = "0" + PASS5;
        //                    }
        //                    string PASS6 = (Convert.ToByte(Convert.ToChar(textBox3.Text.Substring(5, 1)))).ToString("X");
        //                    if (PASS6.Length == 1)
        //                    {
        //                        PASS6 = "0" + PASS6;
        //                    }
        //                    string PASS7 = (Convert.ToByte(Convert.ToChar(textBox3.Text.Substring(6, 1)))).ToString("X");
        //                    if (PASS7.Length == 1)
        //                    {
        //                        PASS7 = "0" + PASS7;
        //                    }
        //                    string PASS8 = (Convert.ToByte(Convert.ToChar(textBox3.Text.Substring(7, 1)))).ToString("X");
        //                    if (PASS8.Length == 1)
        //                    {
        //                        PASS8 = "0" + PASS8;
        //                    }
        //                    string PASS9 = (Convert.ToByte(Convert.ToChar(textBox3.Text.Substring(8, 1)))).ToString("X");
        //                    if (PASS9.Length == 1)
        //                    {
        //                        PASS9 = "0" + PASS9;
        //                    }
        //                    string PASS10 = (Convert.ToByte(Convert.ToChar(textBox3.Text.Substring(9, 1)))).ToString("X");
        //                    if (PASS10.Length == 1)
        //                    {
        //                        PASS10 = "0" + PASS10;
        //                    }
        //                    string PASS11 = (Convert.ToByte(Convert.ToChar(textBox3.Text.Substring(10, 1)))).ToString("X");
        //                    if (PASS11.Length == 1)
        //                    {
        //                        PASS11 = "0" + PASS11;
        //                    }
        //                    string PASS12 = (Convert.ToByte(Convert.ToChar(textBox3.Text.Substring(11, 1)))).ToString("X");
        //                    if (PASS12.Length == 1)
        //                    {
        //                        PASS12 = "0" + PASS12;
        //                    }
        //                    string PASS13 = (Convert.ToByte(Convert.ToChar(textBox3.Text.Substring(12, 1)))).ToString("X");
        //                    if (PASS13.Length == 1)
        //                    {
        //                        PASS13 = "0" + PASS13;
        //                    }
        //                    string PASS14 = (Convert.ToByte(Convert.ToChar(textBox3.Text.Substring(13, 1)))).ToString("X");
        //                    if (PASS14.Length == 1)
        //                    {
        //                        PASS14 = "0" + PASS14;
        //                    }
        //                    string PASS15 = (Convert.ToByte(Convert.ToChar(textBox3.Text.Substring(14, 1)))).ToString("X");
        //                    if (PASS15.Length == 1)
        //                    {
        //                        PASS15 = "0" + PASS15;
        //                    }
        //                    string PASS16 = (Convert.ToByte(Convert.ToChar(textBox3.Text.Substring(15, 1)))).ToString("X");
        //                    if (PASS16.Length == 1)
        //                    {
        //                        PASS16 = "0" + PASS16;
        //                    }
        //                    PT = "C301C1000F" + ob + ob1 + ob2 + ob3 + ob4 + ob5 + attt + "010910" + PASS1 + PASS2 + PASS3 + PASS4 + PASS5 + PASS6 + PASS7 + PASS8 + PASS9 + PASS10 + PASS11 + PASS12 + PASS13 + PASS14 + PASS15 + PASS16;

        //                }

        //            }
        //            else if (setting == "MDReset")
        //            {
        //                PT = "C301C1000900000A0001FF0101120001";
        //            }
        //            else if (setting == "Token Time")
        //            {
        //                PT = "";
        //                if (checkBox4.Checked)
        //                {

        //                    string day = comboBox1.SelectedItem.ToString();
        //                    string hourr = comboBox2.SelectedItem.ToString();
        //                    string min = comboBox3.SelectedItem.ToString();
        //                    string mnth = comboBox8.SelectedItem.ToString();
        //                    string yr = comboBox9.SelectedItem.ToString();

        //                    string s51 = int.Parse(yr.Substring(0, 4)).ToString("X");
        //                    if (s51.Length == 3)
        //                    {
        //                        s51 = "0" + s51;
        //                    }
        //                    string hhtyearr = (s51.ToString()).Substring(0, 2);
        //                    hhtYear1 = Convert.ToString(Convert.ToInt32(hhtyearr, 16), 2);
        //                    hhtYearf1 = Convert.ToInt32(hhtYear1, 2);
        //                    string hhtyearr2 = (s51.ToString()).Substring(2, 2);
        //                    hhtYear11 = Convert.ToString(Convert.ToInt32(hhtyearr2, 16), 2);
        //                    hhtYearf2 = Convert.ToInt32(hhtYear11, 2);
        //                    string hr = int.Parse(hourr).ToString("X");
        //                    byte hrr = (byte)(int.Parse(hr, NumberStyles.HexNumber));
        //                    string mn = int.Parse(min).ToString("X");
        //                    byte minn = (byte)(int.Parse(mn, NumberStyles.HexNumber));
        //                    string dyy = int.Parse(day).ToString("X");
        //                    byte dayy = (byte)(int.Parse(dyy, NumberStyles.HexNumber));
        //                    string mnthh = int.Parse(mnth).ToString("X");
        //                    byte mnn = (byte)(int.Parse(mnthh, NumberStyles.HexNumber));
        //                    string hour = "";
        //                    if (hrr.ToString("X").Length == 1)
        //                    {
        //                        hour = "0" + hrr.ToString("X");
        //                    }
        //                    else
        //                    {
        //                        hour = hrr.ToString("X");
        //                    }
        //                    string minnn = "";
        //                    if (minn.ToString("X").Length == 1)
        //                    {
        //                        minnn = "0" + minn.ToString("X");
        //                    }
        //                    else
        //                    {
        //                        minnn = minn.ToString("X");
        //                    }
        //                    string dayyy = "";
        //                    if (dayy.ToString("X").Length == 1)
        //                    {
        //                        dayyy = "0" + dayy.ToString("X");
        //                    }
        //                    else
        //                    {
        //                        dayyy = dayy.ToString("X");
        //                    }
        //                    string mon = "";
        //                    if (mnn.ToString("X").Length == 1)
        //                    {
        //                        mon = "0" + mnn.ToString("X");
        //                    }
        //                    else
        //                    {
        //                        mon = mnn.ToString("X");
        //                    }
        //                    mon = "";
        //                    if (mnn.ToString("X").Length == 1)
        //                    {
        //                        mon = "0" + mnn.ToString("X");
        //                    }
        //                    else
        //                    {
        //                        mon = mnn.ToString("X");
        //                    }
        //                    string yr1 = "";
        //                    if (hhtYearf1.ToString("X").Length == 1)
        //                    {
        //                        yr1 = "0" + hhtYearf1.ToString("X");
        //                    }
        //                    else
        //                    {
        //                        yr1 = hhtYearf1.ToString("X");
        //                    }
        //                    string yr2 = "";
        //                    if (hhtYearf2.ToString("X").Length == 1)
        //                    {
        //                        yr2 = "0" + hhtYearf2.ToString("X");
        //                    }
        //                    else
        //                    {
        //                        yr2 = hhtYearf2.ToString("X");
        //                    }
        //                    //                                                                           0x09, 0x05, (byte)hhtYearf1, (byte)hhtYearf2, mnn, dayy, 0xFF
        //                    //PT = "C001C1000100005E6016FF0200090C" + yr1 + yr2 + mon + dayyy + "FF" + hour + minnn + "00FF014A00";
        //                    PT = "C101C1000100005E6016FF0200090C" + yr1 + yr2 + mon + dayyy + "FF" + hour + minnn + "00FF014A00";
        //                }
        //                else if (checkBox8.Checked)
        //                {
        //                    string day = comboBox1.SelectedItem.ToString();
        //                    string hourr = comboBox2.SelectedItem.ToString();
        //                    string min = comboBox3.SelectedItem.ToString();
        //                    string mnth = comboBox8.SelectedItem.ToString();
        //                    string yr = comboBox9.SelectedItem.ToString();

        //                    string s51 = int.Parse(yr.Substring(0, 4)).ToString("X");
        //                    if (s51.Length == 3)
        //                    {
        //                        s51 = "0" + s51;
        //                    }
        //                    string hhtyearr = (s51.ToString()).Substring(0, 2);
        //                    hhtYear1 = Convert.ToString(Convert.ToInt32(hhtyearr, 16), 2);
        //                    hhtYearf1 = Convert.ToInt32(hhtYear1, 2);
        //                    string hhtyearr2 = (s51.ToString()).Substring(2, 2);
        //                    hhtYear11 = Convert.ToString(Convert.ToInt32(hhtyearr2, 16), 2);
        //                    hhtYearf2 = Convert.ToInt32(hhtYear11, 2);
        //                    string hr = int.Parse(hourr).ToString("X");
        //                    byte hrr = (byte)(int.Parse(hr, NumberStyles.HexNumber));
        //                    string mn = int.Parse(min).ToString("X");
        //                    byte minn = (byte)(int.Parse(mn, NumberStyles.HexNumber));
        //                    string dyy = int.Parse(day).ToString("X");
        //                    byte dayy = (byte)(int.Parse(dyy, NumberStyles.HexNumber));
        //                    string mnthh = int.Parse(mnth).ToString("X");
        //                    byte mnn = (byte)(int.Parse(mnthh, NumberStyles.HexNumber));
        //                    string hour = "";
        //                    if (hrr.ToString("X").Length == 1)
        //                    {
        //                        hour = "0" + hrr.ToString("X");
        //                    }
        //                    else
        //                    {
        //                        hour = hrr.ToString("X");
        //                    }
        //                    string minnn = "";
        //                    if (minn.ToString("X").Length == 1)
        //                    {
        //                        minnn = "0" + minn.ToString("X");
        //                    }
        //                    else
        //                    {
        //                        minnn = minn.ToString("X");
        //                    }
        //                    string dayyy = "";
        //                    if (dayy.ToString("X").Length == 1)
        //                    {
        //                        dayyy = "0" + dayy.ToString("X");
        //                    }
        //                    else
        //                    {
        //                        dayyy = dayy.ToString("X");
        //                    }
        //                    string mon = "";
        //                    if (mnn.ToString("X").Length == 1)
        //                    {
        //                        mon = "0" + mnn.ToString("X");
        //                    }
        //                    else
        //                    {
        //                        mon = mnn.ToString("X");
        //                    }
        //                    mon = "";
        //                    if (mnn.ToString("X").Length == 1)
        //                    {
        //                        mon = "0" + mnn.ToString("X");
        //                    }
        //                    else
        //                    {
        //                        mon = mnn.ToString("X");
        //                    }
        //                    string yr1 = "";
        //                    if (hhtYearf1.ToString("X").Length == 1)
        //                    {
        //                        yr1 = "0" + hhtYearf1.ToString("X");
        //                    }
        //                    else
        //                    {
        //                        yr1 = hhtYearf1.ToString("X");
        //                    }
        //                    string yr2 = "";
        //                    if (hhtYearf2.ToString("X").Length == 1)
        //                    {
        //                        yr2 = "0" + hhtYearf2.ToString("X");
        //                    }
        //                    else
        //                    {
        //                        yr2 = hhtYearf2.ToString("X");
        //                    }


        //                    PT = "C101C1000100005E6019FF0200090C" + yr1 + yr2 + mon + dayyy + "FF" + hour + minnn + "00FF014A00";
        //                }
        //            }
        //            else if (setting == "Relay time")
        //            {

        //                Int32 at = 2;
        //                string clid = "1";
        //                string gg = at.ToString();

        //                atbyte = (byte)(Int32.Parse(gg, NumberStyles.HexNumber));
        //                string ss = int.Parse(clid).ToString("X");
        //                byte clsv = (byte)(Int32.Parse(ss, NumberStyles.HexNumber));

        //                string val = "1.0.96.128.30.255";
        //                int ind = val.IndexOf(".");

        //                string s = int.Parse(val.Substring(0, ind)).ToString("X");
        //                byte obs = (byte)(int.Parse(s, NumberStyles.HexNumber));

        //                val = val.Remove(0, ind + 1);
        //                int ind1 = val.IndexOf(".");
        //                string s1 = int.Parse(val.Substring(0, ind1)).ToString("X");
        //                byte obs1 = (byte)(int.Parse(s1, NumberStyles.HexNumber));

        //                val = val.Remove(0, ind1 + 1);
        //                int ind2 = val.IndexOf(".");
        //                string s2 = int.Parse(val.Substring(0, ind2)).ToString("X");
        //                byte obs2 = (byte)(int.Parse(s2, NumberStyles.HexNumber));

        //                val = val.Remove(0, ind2 + 1);
        //                int ind3 = val.IndexOf(".");
        //                string s3 = int.Parse(val.Substring(0, ind3)).ToString("X");
        //                byte obs3 = (byte)(int.Parse(s3, NumberStyles.HexNumber));

        //                val = val.Remove(0, ind3 + 1);
        //                int ind4 = val.IndexOf(".");
        //                string s4 = int.Parse(val.Substring(0, ind4)).ToString("X");
        //                byte obs4 = (byte)(int.Parse(s4, NumberStyles.HexNumber));
        //                val = val.Remove(0, ind4 + 1);
        //                string s5 = int.Parse(val.Substring(0, val.Length)).ToString("X");
        //                byte obs5 = (byte)(int.Parse(s5, NumberStyles.HexNumber));
        //                string day = comboBox1.SelectedItem.ToString();
        //                string hourr = comboBox2.SelectedItem.ToString();
        //                string min = comboBox3.SelectedItem.ToString();
        //                string mnth = comboBox8.SelectedItem.ToString();
        //                string yr = comboBox9.SelectedItem.ToString();

        //                string s51 = int.Parse(yr.Substring(0, 4)).ToString("X");
        //                if (s51.Length == 3)
        //                {
        //                    s51 = "0" + s51;
        //                }
        //                string hhtyearr = (s51.ToString()).Substring(0, 2);
        //                hhtYear1 = Convert.ToString(Convert.ToInt32(hhtyearr, 16), 2);
        //                hhtYearf1 = Convert.ToInt32(hhtYear1, 2);
        //                string hhtyearr2 = (s51.ToString()).Substring(2, 2);
        //                hhtYear11 = Convert.ToString(Convert.ToInt32(hhtyearr2, 16), 2);
        //                hhtYearf2 = Convert.ToInt32(hhtYear11, 2);
        //                string hr = int.Parse(hourr).ToString("X");
        //                byte hrr = (byte)(int.Parse(hr, NumberStyles.HexNumber));
        //                string mn = int.Parse(min).ToString("X");
        //                byte minn = (byte)(int.Parse(mn, NumberStyles.HexNumber));
        //                string dyy = int.Parse(day).ToString("X");
        //                byte dayy = (byte)(int.Parse(dyy, NumberStyles.HexNumber));
        //                string mnthh = int.Parse(mnth).ToString("X");
        //                byte mnn = (byte)(int.Parse(mnthh, NumberStyles.HexNumber));


        //                string ob, ob1, ob2, ob3, ob4, ob5, attt = "";
        //                if (obs.ToString("X").Length == 1)
        //                {
        //                    ob = "0" + obs.ToString("X");
        //                }
        //                else
        //                {
        //                    ob = obs.ToString("X");
        //                }
        //                if (obs1.ToString("X").Length == 1)
        //                {
        //                    ob1 = "0" + obs1.ToString("X");
        //                }
        //                else
        //                {
        //                    ob1 = obs1.ToString("X");
        //                }
        //                if (obs2.ToString("X").Length == 1)
        //                {
        //                    ob2 = "0" + obs2.ToString("X");
        //                }
        //                else
        //                {
        //                    ob2 = obs2.ToString("X");
        //                }
        //                if (obs3.ToString("X").Length == 1)
        //                {
        //                    ob3 = "0" + obs3.ToString("X");
        //                }
        //                else
        //                {
        //                    ob3 = obs3.ToString("X");
        //                }
        //                if (obs4.ToString("X").Length == 1)
        //                {
        //                    ob4 = "0" + obs4.ToString("X");
        //                }
        //                else
        //                {
        //                    ob4 = obs4.ToString("X");
        //                }
        //                if (obs5.ToString("X").Length == 1)
        //                {
        //                    ob5 = "0" + obs5.ToString("X");
        //                }
        //                else
        //                {
        //                    ob5 = obs5.ToString("X");
        //                }
        //                if (atbyte.ToString("X").Length == 1)
        //                {
        //                    attt = "0" + atbyte.ToString("X");
        //                }
        //                else
        //                {
        //                    attt = atbyte.ToString("X");
        //                }
        //                string hour = "";
        //                if (hrr.ToString("X").Length == 1)
        //                {
        //                    hour = "0" + hrr.ToString("X");
        //                }
        //                else
        //                {
        //                    hour = hrr.ToString("X");
        //                }
        //                string minnn = "";
        //                if (minn.ToString("X").Length == 1)
        //                {
        //                    minnn = "0" + minn.ToString("X");
        //                }
        //                else
        //                {
        //                    minnn = minn.ToString("X");
        //                }
        //                string dayyy = "";
        //                if (dayy.ToString("X").Length == 1)
        //                {
        //                    dayyy = "0" + dayy.ToString("X");
        //                }
        //                else
        //                {
        //                    dayyy = dayy.ToString("X");
        //                }
        //                string mon = "";
        //                if (mnn.ToString("X").Length == 1)
        //                {
        //                    mon = "0" + mnn.ToString("X");
        //                }
        //                else
        //                {
        //                    mon = mnn.ToString("X");
        //                }
        //                mon = "";
        //                if (mnn.ToString("X").Length == 1)
        //                {
        //                    mon = "0" + mnn.ToString("X");
        //                }
        //                else
        //                {
        //                    mon = mnn.ToString("X");
        //                }
        //                string yr1 = "";
        //                if (hhtYearf1.ToString("X").Length == 1)
        //                {
        //                    yr1 = "0" + hhtYearf1.ToString("X");
        //                }
        //                else
        //                {
        //                    yr1 = hhtYearf1.ToString("X");
        //                }
        //                string yr2 = "";
        //                if (hhtYearf2.ToString("X").Length == 1)
        //                {
        //                    yr2 = "0" + hhtYearf2.ToString("X");
        //                }
        //                else
        //                {
        //                    yr2 = hhtYearf2.ToString("X");
        //                }

        //                string autotime = Convert.ToInt64(textBox4.Text).ToString("X");
        //                if (autotime.Length < 8)
        //                {
        //                    int ln = 8 - autotime.Length;
        //                    for (int y = 0; y < ln; y++)
        //                    {
        //                        autotime = "0" + autotime;
        //                    }
        //                }

        //                string lockout = Convert.ToInt64(textBox5.Text).ToString("X");
        //                if (lockout.Length < 8)
        //                {
        //                    int ln = 8 - lockout.Length;
        //                    for (int y = 0; y < ln; y++)
        //                    {
        //                        lockout = "0" + lockout;
        //                    }
        //                }

        //                string attrelay = Convert.ToInt64(textBox6.Text).ToString("X");
        //                if (attrelay.Length < 2)
        //                {
        //                    int ln = 2 - attrelay.Length;
        //                    for (int y = 0; y < ln; y++)
        //                    {
        //                        attrelay = "0" + attrelay;
        //                    }
        //                }

        //                PT = "C101C10001" + ob + ob1 + ob2 + ob3 + ob4 + ob5 + attt + "00020406" + autotime + "06" + lockout + "11" + attrelay + "090C" + yr1 + yr2 + mon + dayyy + "FF" + hour + minnn + "00" + "FF8000FF";
        //            }
        //            else if (setting == "push time")
        //            {
        //                Int32 at = 4;
        //                string clid = "1";
        //                string gg = at.ToString();

        //                atbyte = (byte)(Int32.Parse(gg, NumberStyles.HexNumber));
        //                string ss = int.Parse(clid).ToString("X");
        //                byte clsv = (byte)(Int32.Parse(ss, NumberStyles.HexNumber));

        //                string val = "0.0.15.0.4.255";
        //                int ind = val.IndexOf(".");

        //                string s = int.Parse(val.Substring(0, ind)).ToString("X");
        //                byte obs = (byte)(int.Parse(s, NumberStyles.HexNumber));

        //                val = val.Remove(0, ind + 1);
        //                int ind1 = val.IndexOf(".");
        //                string s1 = int.Parse(val.Substring(0, ind1)).ToString("X");
        //                byte obs1 = (byte)(int.Parse(s1, NumberStyles.HexNumber));

        //                val = val.Remove(0, ind1 + 1);
        //                int ind2 = val.IndexOf(".");
        //                string s2 = int.Parse(val.Substring(0, ind2)).ToString("X");
        //                byte obs2 = (byte)(int.Parse(s2, NumberStyles.HexNumber));

        //                val = val.Remove(0, ind2 + 1);
        //                int ind3 = val.IndexOf(".");
        //                string s3 = int.Parse(val.Substring(0, ind3)).ToString("X");
        //                byte obs3 = (byte)(int.Parse(s3, NumberStyles.HexNumber));

        //                val = val.Remove(0, ind3 + 1);
        //                int ind4 = val.IndexOf(".");
        //                string s4 = int.Parse(val.Substring(0, ind4)).ToString("X");
        //                byte obs4 = (byte)(int.Parse(s4, NumberStyles.HexNumber));
        //                val = val.Remove(0, ind4 + 1);
        //                string s5 = int.Parse(val.Substring(0, val.Length)).ToString("X");
        //                byte obs5 = (byte)(int.Parse(s5, NumberStyles.HexNumber));



        //                string ob, ob1, ob2, ob3, ob4, ob5, attt = "";
        //                if (obs.ToString("X").Length == 1)
        //                {
        //                    ob = "0" + obs.ToString("X");
        //                }
        //                else
        //                {
        //                    ob = obs.ToString("X");
        //                }
        //                if (obs1.ToString("X").Length == 1)
        //                {
        //                    ob1 = "0" + obs1.ToString("X");
        //                }
        //                else
        //                {
        //                    ob1 = obs1.ToString("X");
        //                }
        //                if (obs2.ToString("X").Length == 1)
        //                {
        //                    ob2 = "0" + obs2.ToString("X");
        //                }
        //                else
        //                {
        //                    ob2 = obs2.ToString("X");
        //                }
        //                if (obs3.ToString("X").Length == 1)
        //                {
        //                    ob3 = "0" + obs3.ToString("X");
        //                }
        //                else
        //                {
        //                    ob3 = obs3.ToString("X");
        //                }
        //                if (obs4.ToString("X").Length == 1)
        //                {
        //                    ob4 = "0" + obs4.ToString("X");
        //                }
        //                else
        //                {
        //                    ob4 = obs4.ToString("X");
        //                }
        //                if (obs5.ToString("X").Length == 1)
        //                {
        //                    ob5 = "0" + obs5.ToString("X");
        //                }
        //                else
        //                {
        //                    ob5 = obs5.ToString("X");
        //                }
        //                if (atbyte.ToString("X").Length == 1)
        //                {
        //                    attt = "0" + atbyte.ToString("X");
        //                }
        //                else
        //                {
        //                    attt = atbyte.ToString("X");
        //                }

        //                PT = "C101C10016" + ob + ob1 + ob2 + ob3 + ob4 + ob5 + attt + "00";
        //                if (comboBox14.SelectedIndex == 0)
        //                {
        //                    PT = PT + "010402020904FF0000000905FFFFFFFFFF02020904FF0F00000905FFFFFFFFFF02020904FF1E00000905FFFFFFFFFF02020904FF2D00000905FFFFFFFFFF";
        //                }
        //                else if (comboBox14.SelectedIndex == 1)
        //                {
        //                    PT = PT + "010202020904FF0000000905FFFFFFFFFF02020904FF1E00000905FFFFFFFFFF";
        //                }
        //                else if (comboBox14.SelectedIndex == 2)
        //                {
        //                    PT = PT + "010102020904FF0000000905FFFFFFFFFF";
        //                }
        //                else if (comboBox14.SelectedIndex == 3)
        //                {
        //                    PT = PT + "010602020904000000000905FFFFFFFFFF02020904040000000905FFFFFFFFFF02020904080000000905FFFFFFFFFF020209040C0000000905FFFFFFFFFF02020904100000000905FFFFFFFFFF02020904140000000905FFFFFFFFFF";
        //                }
        //                else if (comboBox14.SelectedIndex == 4)
        //                {
        //                    PT = PT + "010302020904000000000905FFFFFFFFFF02020904080000000905FFFFFFFFFF02020904100000000905FFFFFFFFFF";
        //                }

        //                else if (comboBox14.SelectedIndex == 5)
        //                {
        //                    PT = PT + "010202020904000000000905FFFFFFFFFF020209040C0000000905FFFFFFFFFF";
        //                }
        //                else if (comboBox14.SelectedIndex == 6)
        //                {
        //                    PT = PT + "010102020904000000000905FFFFFFFFFF";
        //                }
        //                else if (comboBox14.SelectedIndex == 7)
        //                {
        //                    PT = PT + "0100";
        //                }
        //            }
        //            else if (setting == "BILL")
        //            {
        //                string day = comboBox1.SelectedItem.ToString();
        //                string hourr = comboBox2.SelectedItem.ToString();
        //                string min = comboBox3.SelectedItem.ToString();
        //                string hr = int.Parse(hourr).ToString("X");
        //                byte hrr = (byte)(int.Parse(hr, NumberStyles.HexNumber));
        //                string mn = int.Parse(min).ToString("X");
        //                byte minn = (byte)(int.Parse(mn, NumberStyles.HexNumber));
        //                string dyy = int.Parse(day).ToString("X");
        //                byte dayy = (byte)(int.Parse(dyy, NumberStyles.HexNumber));

        //                string hour = "";
        //                if (hrr.ToString("X").Length == 1)
        //                {
        //                    hour = "0" + hrr.ToString("X");
        //                }
        //                else
        //                {
        //                    hour = hrr.ToString("X");
        //                }
        //                string minnn = "";
        //                if (minn.ToString("X").Length == 1)
        //                {
        //                    minnn = "0" + minn.ToString("X");
        //                }
        //                else
        //                {
        //                    minnn = minn.ToString("X");
        //                }
        //                string dayyy = "";
        //                if (dayy.ToString("X").Length == 1)
        //                {
        //                    dayyy = "0" + dayy.ToString("X");
        //                }
        //                else
        //                {
        //                    dayyy = dayy.ToString("X");
        //                }

        //                PT = "C101C1001600000F0000FF0400010102020904" + hour + minnn + "FFFF0905FFFFFF" + dayyy + "FF";
        //            }
        //            else if (setting == "SingleAction")
        //            {
        //                string day = comboBox1.SelectedItem.ToString();
        //                string hourr = comboBox2.SelectedItem.ToString();
        //                string min = comboBox3.SelectedItem.ToString();
        //                string mnth = comboBox8.SelectedItem.ToString();
        //                string yr = comboBox9.SelectedItem.ToString();

        //                string s51 = int.Parse(yr.Substring(0, 4)).ToString("X");
        //                if (s51.Length == 3)
        //                {
        //                    s51 = "0" + s51;
        //                }
        //                string hhtyearr = (s51.ToString()).Substring(0, 2);
        //                hhtYear1 = Convert.ToString(Convert.ToInt32(hhtyearr, 16), 2);
        //                hhtYearf1 = Convert.ToInt32(hhtYear1, 2);
        //                string hhtyearr2 = (s51.ToString()).Substring(2, 2);
        //                hhtYear11 = Convert.ToString(Convert.ToInt32(hhtyearr2, 16), 2);
        //                hhtYearf2 = Convert.ToInt32(hhtYear11, 2);
        //                string hr = int.Parse(hourr).ToString("X");
        //                byte hrr = (byte)(int.Parse(hr, NumberStyles.HexNumber));
        //                string mn = int.Parse(min).ToString("X");
        //                byte minn = (byte)(int.Parse(mn, NumberStyles.HexNumber));
        //                string dyy = int.Parse(day).ToString("X");
        //                byte dayy = (byte)(int.Parse(dyy, NumberStyles.HexNumber));
        //                string mnthh = int.Parse(mnth).ToString("X");
        //                byte mnn = (byte)(int.Parse(mnthh, NumberStyles.HexNumber));


        //                string hour = "";
        //                if (hrr.ToString("X").Length == 1)
        //                {
        //                    hour = "0" + hrr.ToString("X");
        //                }
        //                else
        //                {
        //                    hour = hrr.ToString("X");
        //                }
        //                string minnn = "";
        //                if (minn.ToString("X").Length == 1)
        //                {
        //                    minnn = "0" + minn.ToString("X");
        //                }
        //                else
        //                {
        //                    minnn = minn.ToString("X");
        //                }
        //                string dayyy = "";
        //                if (dayy.ToString("X").Length == 1)
        //                {
        //                    dayyy = "0" + dayy.ToString("X");
        //                }
        //                else
        //                {
        //                    dayyy = dayy.ToString("X");
        //                }
        //                string mon = "";
        //                if (mnn.ToString("X").Length == 1)
        //                {
        //                    mon = "0" + mnn.ToString("X");
        //                }
        //                else
        //                {
        //                    mon = mnn.ToString("X");
        //                }
        //                mon = "";
        //                if (mnn.ToString("X").Length == 1)
        //                {
        //                    mon = "0" + mnn.ToString("X");
        //                }
        //                else
        //                {
        //                    mon = mnn.ToString("X");
        //                }
        //                string yr1 = "";
        //                if (hhtYearf1.ToString("X").Length == 1)
        //                {
        //                    yr1 = "0" + hhtYearf1.ToString("X");
        //                }
        //                else
        //                {
        //                    yr1 = hhtYearf1.ToString("X");
        //                }
        //                string yr2 = "";
        //                if (hhtYearf2.ToString("X").Length == 1)
        //                {
        //                    yr2 = "0" + hhtYearf2.ToString("X");
        //                }
        //                else
        //                {
        //                    yr2 = hhtYearf2.ToString("X");
        //                }

        //                PT = "C101C1001600000F0000FF0400010102020904" + hour + minnn + "FFFF0905" + yr1 + yr2 + mon + dayyy + "FF";
        //            }
        //            else if (setting == "Relay Time")
        //            {
        //                string day = comboBox1.SelectedItem.ToString();
        //                string hourr = comboBox2.SelectedItem.ToString();
        //                string min = comboBox3.SelectedItem.ToString();
        //                string mnth = comboBox8.SelectedItem.ToString();
        //                string yr = comboBox9.SelectedItem.ToString();

        //                string s51 = int.Parse(yr.Substring(0, 4)).ToString("X");
        //                if (s51.Length == 3)
        //                {
        //                    s51 = "0" + s51;
        //                }
        //                string hhtyearr = (s51.ToString()).Substring(0, 2);
        //                hhtYear1 = Convert.ToString(Convert.ToInt32(hhtyearr, 16), 2);
        //                hhtYearf1 = Convert.ToInt32(hhtYear1, 2);
        //                string hhtyearr2 = (s51.ToString()).Substring(2, 2);
        //                hhtYear11 = Convert.ToString(Convert.ToInt32(hhtyearr2, 16), 2);
        //                hhtYearf2 = Convert.ToInt32(hhtYear11, 2);
        //                string hr = int.Parse(hourr).ToString("X");
        //                byte hrr = (byte)(int.Parse(hr, NumberStyles.HexNumber));
        //                string mn = int.Parse(min).ToString("X");
        //                byte minn = (byte)(int.Parse(mn, NumberStyles.HexNumber));
        //                string dyy = int.Parse(day).ToString("X");
        //                byte dayy = (byte)(int.Parse(dyy, NumberStyles.HexNumber));
        //                string mnthh = int.Parse(mnth).ToString("X");
        //                byte mnn = (byte)(int.Parse(mnthh, NumberStyles.HexNumber));
        //                string hour = "";
        //                if (hrr.ToString("X").Length == 1)
        //                {
        //                    hour = "0" + hrr.ToString("X");
        //                }
        //                else
        //                {
        //                    hour = hrr.ToString("X");
        //                }
        //                string minnn = "";
        //                if (minn.ToString("X").Length == 1)
        //                {
        //                    minnn = "0" + minn.ToString("X");
        //                }
        //                else
        //                {
        //                    minnn = minn.ToString("X");
        //                }
        //                string dayyy = "";
        //                if (dayy.ToString("X").Length == 1)
        //                {
        //                    dayyy = "0" + dayy.ToString("X");
        //                }
        //                else
        //                {
        //                    dayyy = dayy.ToString("X");
        //                }
        //                string mon = "";
        //                if (mnn.ToString("X").Length == 1)
        //                {
        //                    mon = "0" + mnn.ToString("X");
        //                }
        //                else
        //                {
        //                    mon = mnn.ToString("X");
        //                }
        //                mon = "";
        //                if (mnn.ToString("X").Length == 1)
        //                {
        //                    mon = "0" + mnn.ToString("X");
        //                }
        //                else
        //                {
        //                    mon = mnn.ToString("X");
        //                }
        //                string yr1 = "";
        //                if (hhtYearf1.ToString("X").Length == 1)
        //                {
        //                    yr1 = "0" + hhtYearf1.ToString("X");
        //                }
        //                else
        //                {
        //                    yr1 = hhtYearf1.ToString("X");
        //                }
        //                string yr2 = "";
        //                if (hhtYearf2.ToString("X").Length == 1)
        //                {
        //                    yr2 = "0" + hhtYearf2.ToString("X");
        //                }
        //                else
        //                {
        //                    yr2 = hhtYearf2.ToString("X");
        //                }

        //                string autotime = Convert.ToInt64(textBox4.Text).ToString("X");
        //                if (autotime.Length < 8)
        //                {
        //                    int ln = 8 - autotime.Length;
        //                    for (int y = 0; y < ln; y++)
        //                    {
        //                        autotime = "0" + autotime;
        //                    }
        //                }

        //                string lockout = Convert.ToInt64(textBox5.Text).ToString("X");
        //                if (lockout.Length < 8)
        //                {
        //                    int ln = 8 - lockout.Length;
        //                    for (int y = 0; y < ln; y++)
        //                    {
        //                        lockout = "0" + lockout;
        //                    }
        //                }

        //                string attrelay = Convert.ToInt64(textBox6.Text).ToString("X");
        //                if (attrelay.Length < 2)
        //                {
        //                    int ln = 2 - attrelay.Length;
        //                    for (int y = 0; y < ln; y++)
        //                    {
        //                        attrelay = "0" + attrelay;
        //                    }
        //                }
        //                //                                                                           0x09, 0x05, (byte)hhtYearf1, (byte)hhtYearf2, mnn, dayy, 0xFF
        //                // string PT = "C101C10001" + ob + ob1 + ob2 + ob3 + ob4 + ob5 + attt + "000204060000012C06000007081104090C"+yr1+yr2+mon + dayyy + "FF" + hour + minnn+"00"+"FF8000FF";
        //                PT = "C101C10001010060801EFF0200020406" + autotime + "06" + lockout + "11" + attrelay + "090C" + yr1 + yr2 + mon + dayyy + "FF" + hour + minnn + "00" + "FF8000FF";
        //            }
        //            else if (setting == "Push Time")
        //            {
        //                PT = "C101C1001600000F0004FF0400";
        //                if (comboBox14.SelectedIndex == 0)
        //                {
        //                    PT = PT + "010402020904FF0000000905FFFFFFFFFF02020904FF0F00000905FFFFFFFFFF02020904FF1E00000905FFFFFFFFFF02020904FF2D00000905FFFFFFFFFF";
        //                }
        //                else if (comboBox14.SelectedIndex == 1)
        //                {
        //                    PT = PT + "010202020904FF0000000905FFFFFFFFFF02020904FF1E00000905FFFFFFFFFF";
        //                }
        //                else if (comboBox14.SelectedIndex == 2)
        //                {
        //                    PT = PT + "010102020904FF0000000905FFFFFFFFFF";
        //                }
        //                else if (comboBox14.SelectedIndex == 3)
        //                {
        //                    PT = PT + "010602020904000000000905FFFFFFFFFF02020904040000000905FFFFFFFFFF02020904080000000905FFFFFFFFFF020209040C0000000905FFFFFFFFFF02020904100000000905FFFFFFFFFF02020904140000000905FFFFFFFFFF";
        //                }
        //                else if (comboBox14.SelectedIndex == 4)
        //                {
        //                    PT = PT + "010302020904000000000905FFFFFFFFFF02020904080000000905FFFFFFFFFF02020904100000000905FFFFFFFFFF";
        //                }

        //                else if (comboBox14.SelectedIndex == 5)
        //                {
        //                    PT = PT + "010202020904000000000905FFFFFFFFFF020209040C0000000905FFFFFFFFFF";
        //                }
        //                else if (comboBox14.SelectedIndex == 6)
        //                {
        //                    PT = PT + "010102020904000000000905FFFFFFFFFF";
        //                }
        //                else if (comboBox14.SelectedIndex == 7)
        //                {
        //                    PT = PT + "0100";
        //                }
        //            }
        //            else if (setting == "Real Time Clock (Date and Time)")
        //            {
        //                byte dayy = 0;
        //                byte mnn = 0;
        //                byte hrr = 0;
        //                byte minn = 0;
        //                byte yrr = 0;
        //                byte yrr1 = 0;
        //                //  byte secc = 0;
        //                if (radioButton1.Checked)
        //                {

        //                    time = true;
        //                    //if (!serialPort1.IsOpen)
        //                    //    serialPort1.Open();

        //                    DateTime dt = DateTime.Now;

        //                    hhtsecond2 = dt.Second;
        //                    string secc = hhtsecond2.ToString();
        //                    if (secc.Length == 1)
        //                    {
        //                        secc = "0" + secc;
        //                    }
        //                    hhtsecond1 = int.Parse(secc.Substring(0, 2)).ToString("X");
        //                    string hhtsecondd = Convert.ToString(Convert.ToInt32(hhtsecond1, 16), 2);
        //                    hhtsecond = Convert.ToInt32(hhtsecondd, 2);
        //                    //   hhtsecond1 = Convert.ToString(Convert.ToInt32(hhtsecond2.ToString(), 16), 2);
        //                    //    hhtsecond = Convert.ToInt32(hhtsecond1, 2);

        //                    hhtminute2 = dt.Minute;
        //                    string minuu = hhtminute2.ToString();
        //                    if (minuu.Length == 1)
        //                    {
        //                        minuu = "0" + minuu;
        //                    }
        //                    hhtminutes1 = int.Parse(minuu.Substring(0, 2)).ToString("X");
        //                    string hhtminutee = Convert.ToString(Convert.ToInt32(hhtminutes1, 16), 2);

        //                    hhtminute = Convert.ToInt32(hhtminutee, 2);
        //                    //   hhtminutes1 = Convert.ToString(Convert.ToInt32(hhtminute2.ToString(), 16), 2);
        //                    //   hhtminute = Convert.ToInt32(hhtminutes1, 2);

        //                    hhthour2 = dt.Hour;
        //                    string hou = hhthour2.ToString();
        //                    if (hou.Length == 1)
        //                    {
        //                        hou = "0" + hou;
        //                    }
        //                    hhthour1 = int.Parse(textBox2.Text.Substring(0, 2)).ToString("X");
        //                    string hhthourr = Convert.ToString(Convert.ToInt32(hhthour1, 16), 2);
        //                    //  hhthour1 = Convert.ToString(Convert.ToInt32(textBox2.Text.Substring(0, 2), 16), 2);
        //                    hhthour = Convert.ToInt32(hhthourr, 2);
        //                    //  hhthour1 = Convert.ToString(Convert.ToInt32(hhthour2.ToString(), 16), 2);
        //                    // hhthour = Convert.ToInt32(hhthour1, 2);


        //                    hhtDate2 = dt.Day;
        //                    string dtt1 = hhtDate2.ToString();
        //                    if (dtt1.Length == 1)
        //                    {
        //                        dtt1 = "0" + dtt1;
        //                    }
        //                    hhtDate1 = int.Parse(dtt1.Substring(0, 2)).ToString("X");
        //                    string hhtdatee = Convert.ToString(Convert.ToInt32(hhtDate1, 16), 2);

        //                    hhtDate = Convert.ToInt32(hhtdatee, 2);
        //                    //  hhtDate1 = Convert.ToString(Convert.ToInt32(hhtDate2.ToString(), 16), 2);
        //                    //  hhtDate = Convert.ToInt32(hhtDate1, 2);

        //                    hhtMonth2 = dt.Month;
        //                    string monn = hhtMonth2.ToString();
        //                    if (monn.Length == 1)
        //                    {
        //                        monn = "0" + monn;
        //                    }
        //                    hhtMonth1 = int.Parse(monn).ToString("X");
        //                    string hhtmonthh = Convert.ToString(Convert.ToInt32(hhtMonth1, 16), 2);

        //                    hhtMonth = Convert.ToInt32(hhtmonthh, 2);
        //                    //      hhtMonth1 = Convert.ToString(Convert.ToInt32(hhtMonth2.ToString(), 16), 2);
        //                    //     hhtMonth = Convert.ToInt32(hhtMonth1, 2);

        //                    hhtYear2 = dt.Year;
        //                    string hhtyearrch = (hhtYear2.ToString()).Substring(0, 4);
        //                    string s51 = int.Parse(hhtyearrch.Substring(0, 4)).ToString("X");
        //                    if (s51.Length == 3)
        //                    {
        //                        s51 = "0" + s51;
        //                    }
        //                    string hhtyearr = (s51.ToString()).Substring(0, 2);
        //                    hhtYear1 = Convert.ToString(Convert.ToInt32(hhtyearr, 16), 2);
        //                    hhtYearf1 = Convert.ToInt32(hhtYear1, 2);
        //                    string hhtyearr2 = (s51.ToString()).Substring(2, 2);
        //                    hhtYear11 = Convert.ToString(Convert.ToInt32(hhtyearr2, 16), 2);
        //                    hhtYearf2 = Convert.ToInt32(hhtYear11, 2);
        //                    string mt = "";
        //                    string dtt = "";
        //                    if (hhtMonth2.ToString().Length == 1)
        //                    {
        //                        mt = "0" + hhtMonth2.ToString();
        //                    }
        //                    else
        //                    {
        //                        mt = hhtMonth2.ToString();
        //                    }
        //                    if (hhtDate2.ToString().Length == 1)
        //                    {
        //                        dtt = "0" + hhtDate2.ToString();
        //                    }
        //                    else
        //                    {
        //                        dtt = hhtDate2.ToString();
        //                    }
        //                    textBox1.Text = dtt + mt + hhtyearr.ToString();
        //                    textBox2.Text = hhthour2.ToString() + hhtminute2.ToString() + hhtsecond2.ToString();

        //                }
        //                if (radioButton2.Checked)
        //                {
        //                    time = true;
        //                    hhtDate1 = int.Parse(textBox1.Text.Substring(0, 2)).ToString("X");
        //                    string hhtdatee = Convert.ToString(Convert.ToInt32(hhtDate1, 16), 2);
        //                    //  hhtDate1 = Convert.ToString(Convert.ToInt32(textBox1.Text.Substring(0, 2), 16), 2);
        //                    hhtDate = Convert.ToInt32(hhtdatee, 2);
        //                    hhtMonth1 = int.Parse(textBox1.Text.Substring(2, 2)).ToString("X");
        //                    string hhtmonthh = Convert.ToString(Convert.ToInt32(hhtMonth1, 16), 2);
        //                    // hhtMonth1 = Convert.ToString(Convert.ToInt32(textBox1.Text.Substring(2, 2), 16), 2);
        //                    hhtMonth = Convert.ToInt32(hhtmonthh, 2);
        //                    hhtYear1 = Convert.ToString(Convert.ToInt32(textBox1.Text.Substring(4, 2)));
        //                    // hhtYear1 = Convert.ToString(Convert.ToInt32(textBox1.Text.Substring(4, 2), 16), 2);
        //                    hhtYear1 = "20" + hhtYear1;
        //                    string s51 = int.Parse(hhtYear1.Substring(0, 4)).ToString("X");
        //                    if (s51.Length == 3)
        //                    {
        //                        s51 = "0" + s51;
        //                    }
        //                    string hhtyearr = (s51.ToString()).Substring(0, 2);
        //                    hhtYear1 = Convert.ToString(Convert.ToInt32(hhtyearr, 16), 2);
        //                    hhtYearf1 = Convert.ToInt32(hhtYear1, 2);
        //                    string hhtyearr2 = (s51.ToString()).Substring(2, 2);
        //                    hhtYear11 = Convert.ToString(Convert.ToInt32(hhtyearr2, 16), 2);
        //                    hhtYearf2 = Convert.ToInt32(hhtYear11, 2);
        //                    //  hhtYear = Convert.ToInt32(hhtYear1, 2);
        //                    hhthour1 = int.Parse(textBox2.Text.Substring(0, 2)).ToString("X");
        //                    string hhthourr = Convert.ToString(Convert.ToInt32(hhthour1, 16), 2);
        //                    //  hhthour1 = Convert.ToString(Convert.ToInt32(textBox2.Text.Substring(0, 2), 16), 2);
        //                    hhthour = Convert.ToInt32(hhthourr, 2);
        //                    hhtminutes1 = int.Parse(textBox2.Text.Substring(2, 2)).ToString("X");
        //                    string hhtminutee = Convert.ToString(Convert.ToInt32(hhtminutes1, 16), 2);
        //                    //   hhtminutes1 = Convert.ToString(Convert.ToInt32(textBox2.Text.Substring(2, 2), 16), 2);
        //                    hhtminute = Convert.ToInt32(hhtminutee, 2);
        //                    hhtsecond1 = int.Parse(textBox2.Text.Substring(4, 2)).ToString("X");
        //                    string hhtsecondd = Convert.ToString(Convert.ToInt32(hhtsecond1, 16), 2);
        //                    //   hhtsecond1 = Convert.ToString(Convert.ToInt32(textBox2.Text.Substring(4, 2), 16), 2);
        //                    hhtsecond = Convert.ToInt32(hhtsecondd, 2);

        //                }



        //                string hour = "";
        //                if (hhthour.ToString("X").Length == 1)
        //                {
        //                    hour = "0" + hhthour.ToString("X");
        //                }
        //                else
        //                {
        //                    hour = hhthour.ToString("X");
        //                }
        //                string minnn = "";
        //                if (hhtminute.ToString("X").Length == 1)
        //                {
        //                    minnn = "0" + hhtminute.ToString("X");
        //                }
        //                else
        //                {
        //                    minnn = hhtminute.ToString("X");
        //                }
        //                string seccc = "";
        //                if (hhtsecond.ToString("X").Length == 1)
        //                {
        //                    seccc = "0" + hhtsecond.ToString("X");
        //                }
        //                else
        //                {
        //                    seccc = hhtsecond.ToString("X");
        //                }
        //                string datee = "";

        //                if (hhtDate.ToString("X").Length == 1)
        //                {
        //                    datee = "0" + hhtDate.ToString("X");
        //                }
        //                else
        //                {
        //                    datee = hhtDate.ToString("X");
        //                }
        //                string mon = "";

        //                if (hhtMonth.ToString("X").Length == 1)
        //                {
        //                    mon = "0" + hhtMonth.ToString("X");
        //                }
        //                else
        //                {
        //                    mon = hhtMonth.ToString("X");
        //                }
        //                string yr1 = "";
        //                if (hhtYearf1.ToString("X").Length == 1)
        //                {
        //                    yr1 = "0" + hhtYearf1.ToString("X");
        //                }
        //                else
        //                {
        //                    yr1 = hhtYearf1.ToString("X");
        //                }
        //                string yr2 = "";
        //                if (hhtYearf2.ToString("X").Length == 1)
        //                {
        //                    yr2 = "0" + hhtYearf2.ToString("X");
        //                }
        //                else
        //                {
        //                    yr2 = hhtYearf2.ToString("X");
        //                }

        //                PT = "C101C100080000010000FF0200090B" + yr1 + yr2 + mon + datee + "FF" + hour + minnn + seccc + "FFFFFF";
        //            }
        //            else if (setting == "Token")
        //            {
        //                if (textBox3.Text != "")
        //                {
        //                    if (checkBox8.Checked)
        //                    {
        //                        if (int.Parse(textBox3.Text) > 0)
        //                        {
        //                            // Continue to the next step
        //                        }
        //                        else
        //                        {
        //                            MessageBox.Show("Value should not be negative or zero.");
        //                            textBox3.Text = "";
        //                            return; // Exit the method or block
        //                        }
        //                    }

        //                    if (checkBox4.Checked)
        //                    {
        //                        if (textBox3.Text != "")
        //                        {


        //                            Int32 val = Convert.ToInt32(textBox3.Text);

        //                            string PTT = val.ToString("X");
        //                            int zero = 8 - PTT.Length;
        //                            if (zero != 0)
        //                            {

        //                                for (int qe = 0; qe < zero; qe++)
        //                                {
        //                                    PTT = "0" + PTT;
        //                                }
        //                            }

        //                            PT = "C101C1000100005E6015FF020006";
        //                            PT = PT + PTT;
        //                        }

        //                    }
        //                    else if (checkBox8.Checked)
        //                    {
        //                        if (textBox3.Text != "")
        //                        {


        //                            UInt32 val = Convert.ToUInt32(textBox3.Text);

        //                            string PTT = val.ToString("X");
        //                            int zero = 8 - PTT.Length;
        //                            if (zero != 0)
        //                            {

        //                                for (int qe = 0; qe < zero; qe++)
        //                                {
        //                                    PTT = "0" + PTT;
        //                                }
        //                            }

        //                            PT = "C101C1000100005E6017FF020005";
        //                            PT = PT + PTT;
        //                        }

        //                    }
        //                    else if (checkBox9.Checked)
        //                    {
        //                        if (textBox3.Text != "")
        //                        {


        //                            Int32 val = Convert.ToInt32(textBox3.Text);

        //                            string PTT = val.ToString("X");
        //                            int zero = 8 - PTT.Length;
        //                            if (zero != 0)
        //                            {

        //                                for (int qe = 0; qe < zero; qe++)
        //                                {
        //                                    PTT = "0" + PTT;
        //                                }
        //                            }

        //                            PT = "C101C1000100005E6018FF020005";
        //                            PT = PT + PTT;
        //                        }

        //                    }
        //                }

        //            }
        //            else if (setting == "Load limit")
        //            {
        //                if (textBox3.Text != "")
        //                {


        //                    //UInt32 val = Convert.ToUInt32(textBox3.Text);

        //                    //string PTT = val.ToString("X");
        //                    //int zero = 4 - PTT.Length;
        //                    //if (zero != 0)
        //                    //{

        //                    //    for (int qe = 0; qe < zero; qe++)
        //                    //    {
        //                    //        PTT = "0" + PTT;
        //                    //    }
        //                    //}

        //                    string vi = textBox3.Text;
        //                    UInt64 jj = Convert.ToUInt64(vi);
        //                    //Int32 jj = Convert.ToInt32(vi);
        //                    string hexVa = jj.ToString("X");
        //                    if (hexVa.Length != 8)
        //                    {
        //                        int ln = 8 - hexVa.Length;
        //                        for (int u = 0; u < ln; u++)
        //                        {
        //                            hexVa = "0" + hexVa;
        //                        }
        //                    }

        //                    PT = "C101C100470000110000FF040006";
        //                    PT = PT + hexVa;
        //                }

        //            }
        //            //else if (setting == "IP")
        //            //{
        //            //    if (textBox3.Text != "")
        //            //    {


        //            //        PT = "C101C100280000190900FF030002031600092E";

        //            //        string ipv6 = textBox3.Text;
        //            //        byte[] valbyte = System.Text.Encoding.ASCII.GetBytes(ipv6);
        //            //        for (int i = 0; i < valbyte.Length; i++)
        //            //        {
        //            //            PT = PT + valbyte[i].ToString("X");
        //            //        }
        //            //        PT = PT + "1600";
        //            //    }

        //            //}
        //            else if (setting == "IP")
        //            {
        //                if (textBox3.Text != "")
        //                {
        //                    string ipv6 = textBox3.Text;
        //                    byte[] valbyte = System.Text.Encoding.ASCII.GetBytes(ipv6);

        //                    PT = "C101C100280000190900FF030002031600" + "09" + valbyte.Length.ToString("X2");
        //                    for (int i = 0; i < valbyte.Length; i++)
        //                        PT = PT + valbyte[i].ToString("X2");
        //                    PT = PT + "1600";
        //                }
        //            }

        //            else if (setting == "APN" && textBox3.Text != "")
        //            {
        //                if (textBox3.Text != "")
        //                {

        //                    string apnpt = "";
        //                    string apn = textBox3.Text;
        //                    byte[] valbyte = System.Text.Encoding.ASCII.GetBytes(apn);
        //                    for (int i = 0; i < valbyte.Length; i++)
        //                    {
        //                        apnpt = apnpt + valbyte[i].ToString("X");
        //                    }
        //                    string apnln = valbyte.Length.ToString("X");
        //                    if (apnln.Length != 2)
        //                    {
        //                        apnln = "0" + apnln;
        //                    }
        //                    PT = "C101C1002D0000190400FF0200" + "09" + apnln + apnpt;

        //                }

        //            }
        //            //else if (setting == "Calender" && textBox3.Text != "")
        //            //{
        //            //    if (textBox3.Text != "")
        //            //    {

        //            //        Int32 at = 6;
        //            //        string clid = "20";
        //            //        string gg = at.ToString();
        //            //        //   byte atbyte = (byte)(Int32.Parse(gg, NumberStyles.HexNumber) + 1);
        //            //        atbyte = (byte)(Int32.Parse(gg, NumberStyles.HexNumber));
        //            //        string ss = int.Parse(clid).ToString("X");
        //            //        byte clsv = (byte)(Int32.Parse(ss, NumberStyles.HexNumber));

        //            //        string val = "0.0.13.0.0.255";
        //            //        int ind = val.IndexOf(".");
        //            //        // string s = val.Substring(0, ind).ToString("X");
        //            //        string s = int.Parse(val.Substring(0, ind)).ToString("X");
        //            //        byte obs = (byte)(int.Parse(s, NumberStyles.HexNumber));

        //            //        val = val.Remove(0, ind + 1);
        //            //        int ind1 = val.IndexOf(".");
        //            //        string s1 = int.Parse(val.Substring(0, ind1)).ToString("X");
        //            //        byte obs1 = (byte)(int.Parse(s1, NumberStyles.HexNumber));

        //            //        val = val.Remove(0, ind1 + 1);
        //            //        int ind2 = val.IndexOf(".");
        //            //        string s2 = int.Parse(val.Substring(0, ind2)).ToString("X");
        //            //        byte obs2 = (byte)(int.Parse(s2, NumberStyles.HexNumber));
        //            //        // byte[] array2 = Encoding.ASCII.GetBytes(s2);
        //            //        //byte obsb2 = Convert.ToByte(s2);
        //            //        val = val.Remove(0, ind2 + 1);
        //            //        int ind3 = val.IndexOf(".");
        //            //        string s3 = int.Parse(val.Substring(0, ind3)).ToString("X");
        //            //        byte obs3 = (byte)(int.Parse(s3, NumberStyles.HexNumber));

        //            //        val = val.Remove(0, ind3 + 1);
        //            //        int ind4 = val.IndexOf(".");
        //            //        string s4 = int.Parse(val.Substring(0, ind4)).ToString("X");
        //            //        byte obs4 = (byte)(int.Parse(s4, NumberStyles.HexNumber));

        //            //        val = val.Remove(0, ind4 + 1);
        //            //        string s5 = int.Parse(val.Substring(0, val.Length)).ToString("X");
        //            //        byte obs5 = (byte)(int.Parse(s5, NumberStyles.HexNumber));

        //            //        string ob, ob1, ob2, ob3, ob4, ob5, attt = "";
        //            //        if (obs.ToString("X").Length == 1)
        //            //        {
        //            //            ob = "0" + obs.ToString("X");
        //            //        }
        //            //        else
        //            //        {
        //            //            ob = obs.ToString("X");
        //            //        }
        //            //        if (obs1.ToString("X").Length == 1)
        //            //        {
        //            //            ob1 = "0" + obs1.ToString("X");
        //            //        }
        //            //        else
        //            //        {
        //            //            ob1 = obs1.ToString("X");
        //            //        }
        //            //        if (obs2.ToString("X").Length == 1)
        //            //        {
        //            //            ob2 = "0" + obs2.ToString("X");
        //            //        }
        //            //        else
        //            //        {
        //            //            ob2 = obs2.ToString("X");
        //            //        }
        //            //        if (obs3.ToString("X").Length == 1)
        //            //        {
        //            //            ob3 = "0" + obs3.ToString("X");
        //            //        }
        //            //        else
        //            //        {
        //            //            ob3 = obs3.ToString("X");
        //            //        }
        //            //        if (obs4.ToString("X").Length == 1)
        //            //        {
        //            //            ob4 = "0" + obs4.ToString("X");
        //            //        }
        //            //        else
        //            //        {
        //            //            ob4 = obs4.ToString("X");
        //            //        }
        //            //        if (obs5.ToString("X").Length == 1)
        //            //        {
        //            //            ob5 = "0" + obs5.ToString("X");
        //            //        }
        //            //        else
        //            //        {
        //            //            ob5 = obs5.ToString("X");
        //            //        }
        //            //        if (atbyte.ToString("X").Length == 1)
        //            //        {
        //            //            attt = "0" + atbyte.ToString("X");
        //            //        }
        //            //        else
        //            //        {
        //            //            attt = atbyte.ToString("X");
        //            //        }
        //            //        PT = "C101C10014" + ob + ob1 + ob2 + ob3 + ob4 + ob5 + attt + "0009";

        //            //        string name = textBox3.Text;
        //            //        string callen = (Convert.ToInt16(name.Length)).ToString();
        //            //        byte a11 = Convert.ToByte(callen);
        //            //        ob = "";
        //            //        if (a11.ToString("X").Length == 1)
        //            //        {
        //            //            ob = "0" + a11.ToString("X");
        //            //        }
        //            //        else
        //            //        {
        //            //            ob = a11.ToString("X");
        //            //        }
        //            //        PT = PT + ob;

        //            //        byte[] bHex = Encoding.ASCII.GetBytes(name);

        //            //        for (int h = 0; h < bHex.Length; h++)
        //            //        {
        //            //            if (bHex[h].ToString("X").Length == 1)
        //            //            {
        //            //                ob = "0" + bHex[h].ToString("X");
        //            //            }
        //            //            else
        //            //            {
        //            //                ob = bHex[h].ToString("X");
        //            //            }
        //            //            PT = PT + ob;

        //            //        }

        //            //    }

        //            //}
        //            //else if (setting == "Season")
        //            //{
        //            //    if (textBox3.Text == "")
        //            //    {

        //            //        Int32 at = 7;
        //            //        string clid = "20";
        //            //        string gg = at.ToString();
        //            //        //   byte atbyte = (byte)(Int32.Parse(gg, NumberStyles.HexNumber) + 1);
        //            //        atbyte = (byte)(Int32.Parse(gg, NumberStyles.HexNumber));
        //            //        string ss = int.Parse(clid).ToString("X");
        //            //        byte clsv = (byte)(Int32.Parse(ss, NumberStyles.HexNumber));

        //            //        string val = "0.0.13.0.0.255";
        //            //        int ind = val.IndexOf(".");
        //            //        // string s = val.Substring(0, ind).ToString("X");
        //            //        string s = int.Parse(val.Substring(0, ind)).ToString("X");
        //            //        byte obs = (byte)(int.Parse(s, NumberStyles.HexNumber));

        //            //        val = val.Remove(0, ind + 1);
        //            //        int ind1 = val.IndexOf(".");
        //            //        string s1 = int.Parse(val.Substring(0, ind1)).ToString("X");
        //            //        byte obs1 = (byte)(int.Parse(s1, NumberStyles.HexNumber));

        //            //        val = val.Remove(0, ind1 + 1);
        //            //        int ind2 = val.IndexOf(".");
        //            //        string s2 = int.Parse(val.Substring(0, ind2)).ToString("X");
        //            //        byte obs2 = (byte)(int.Parse(s2, NumberStyles.HexNumber));

        //            //        val = val.Remove(0, ind2 + 1);
        //            //        int ind3 = val.IndexOf(".");
        //            //        string s3 = int.Parse(val.Substring(0, ind3)).ToString("X");
        //            //        byte obs3 = (byte)(int.Parse(s3, NumberStyles.HexNumber));

        //            //        val = val.Remove(0, ind3 + 1);
        //            //        int ind4 = val.IndexOf(".");
        //            //        string s4 = int.Parse(val.Substring(0, ind4)).ToString("X");
        //            //        byte obs4 = (byte)(int.Parse(s4, NumberStyles.HexNumber));

        //            //        val = val.Remove(0, ind4 + 1);
        //            //        string s5 = int.Parse(val.Substring(0, val.Length)).ToString("X");
        //            //        byte obs5 = (byte)(int.Parse(s5, NumberStyles.HexNumber));
        //            //        string ob, ob1, ob2, ob3, ob4, ob5, attt = "";
        //            //        if (obs.ToString("X").Length == 1)
        //            //        {
        //            //            ob = "0" + obs.ToString("X");
        //            //        }
        //            //        else
        //            //        {
        //            //            ob = obs.ToString("X");
        //            //        }
        //            //        if (obs1.ToString("X").Length == 1)
        //            //        {
        //            //            ob1 = "0" + obs1.ToString("X");
        //            //        }
        //            //        else
        //            //        {
        //            //            ob1 = obs1.ToString("X");
        //            //        }
        //            //        if (obs2.ToString("X").Length == 1)
        //            //        {
        //            //            ob2 = "0" + obs2.ToString("X");
        //            //        }
        //            //        else
        //            //        {
        //            //            ob2 = obs2.ToString("X");
        //            //        }
        //            //        if (obs3.ToString("X").Length == 1)
        //            //        {
        //            //            ob3 = "0" + obs3.ToString("X");
        //            //        }
        //            //        else
        //            //        {
        //            //            ob3 = obs3.ToString("X");
        //            //        }
        //            //        if (obs4.ToString("X").Length == 1)
        //            //        {
        //            //            ob4 = "0" + obs4.ToString("X");
        //            //        }
        //            //        else
        //            //        {
        //            //            ob4 = obs4.ToString("X");
        //            //        }
        //            //        if (obs5.ToString("X").Length == 1)
        //            //        {
        //            //            ob5 = "0" + obs5.ToString("X");
        //            //        }
        //            //        else
        //            //        {
        //            //            ob5 = obs5.ToString("X");
        //            //        }
        //            //        if (atbyte.ToString("X").Length == 1)
        //            //        {
        //            //            attt = "0" + atbyte.ToString("X");
        //            //        }
        //            //        else
        //            //        {
        //            //            attt = atbyte.ToString("X");
        //            //        }
        //            //        PT = "C101C10014" + ob + ob1 + ob2 + ob3 + ob4 + ob5 + attt + "0001";


        //            //        ob = "";
        //            //        // string callen1 = (Convert.ToInt16(comboBox11.SelectedItem.ToString())).ToString();
        //            //        string callen1 = (Convert.ToInt16(dataGridView3.Rows.Count)).ToString();
        //            //        byte a = Convert.ToByte(callen1);
        //            //        if (a.ToString("X").Length == 1)
        //            //        {
        //            //            ob = "0" + a.ToString("X");
        //            //        }
        //            //        PT = PT + ob;
        //            //        for (int j = 0; j < dataGridView3.Rows.Count; j++)
        //            //        {
        //            //            byte a1 = 02;
        //            //            ob = "";
        //            //            if (a1.ToString("X").Length == 1)
        //            //            {
        //            //                ob = "0" + a1.ToString("X");
        //            //            }
        //            //            else
        //            //            {
        //            //                ob = a1.ToString("X");
        //            //            }
        //            //            PT = PT + ob;
        //            //            byte a0 = 03;
        //            //            ob = "";
        //            //            if (a0.ToString("X").Length == 1)
        //            //            {
        //            //                ob = "0" + a0.ToString("X");
        //            //            }
        //            //            else
        //            //            {
        //            //                ob = a0.ToString("X");
        //            //            }
        //            //            PT = PT + ob;
        //            //            byte a2 = 09;
        //            //            ob = "";
        //            //            if (a2.ToString("X").Length == 1)
        //            //            {
        //            //                ob = "0" + a2.ToString("X");
        //            //            }
        //            //            else
        //            //            {
        //            //                ob = a2.ToString("X");
        //            //            }
        //            //            PT = PT + ob;
        //            //            string hr = dataGridView3.Rows[j].Cells[0].Value.ToString();
        //            //            string ca1 = (Convert.ToInt16(hr.Length)).ToString();
        //            //            byte a3 = Convert.ToByte(ca1);
        //            //            ob = "";
        //            //            if (a3.ToString("X").Length == 1)
        //            //            {
        //            //                ob = "0" + a3.ToString("X");
        //            //            }
        //            //            else
        //            //            {
        //            //                ob = a3.ToString("X");
        //            //            }
        //            //            PT = PT + ob;

        //            //            byte[] bHex1 = Encoding.ASCII.GetBytes(hr);

        //            //            for (int h = 0; h < bHex1.Length; h++)
        //            //            {
        //            //                ob = "";
        //            //                if (bHex1[h].ToString("X").Length == 1)
        //            //                {
        //            //                    ob = "0" + bHex1[h].ToString("X");
        //            //                }
        //            //                else
        //            //                {
        //            //                    ob = bHex1[h].ToString("X");
        //            //                }
        //            //                PT = PT + ob;


        //            //            }
        //            //            byte a4 = 09;
        //            //            ob = "";
        //            //            if (a4.ToString("X").Length == 1)
        //            //            {
        //            //                ob = "0" + a4.ToString("X");
        //            //            }
        //            //            else
        //            //            {
        //            //                ob = a4.ToString("X");
        //            //            }
        //            //            PT = PT + ob;
        //            //            string ch2 = "0C";
        //            //            byte a5 = (byte)(int.Parse(ch2, NumberStyles.HexNumber));
        //            //            ob = "";
        //            //            if (a5.ToString("X").Length == 1)
        //            //            {
        //            //                ob = "0" + a5.ToString("X");
        //            //            }
        //            //            else
        //            //            {
        //            //                ob = a5.ToString("X");
        //            //            }
        //            //            PT = PT + ob;
        //            //            string ch3 = "FF";
        //            //            byte a6 = (byte)(int.Parse(ch3, NumberStyles.HexNumber));
        //            //            ob = "";
        //            //            if (a6.ToString("X").Length == 1)
        //            //            {
        //            //                ob = "0" + a6.ToString("X");
        //            //            }
        //            //            else
        //            //            {
        //            //                ob = a6.ToString("X");
        //            //            }
        //            //            PT = PT + ob;
        //            //            string ch4 = "FF";
        //            //            byte a7 = (byte)(int.Parse(ch4, NumberStyles.HexNumber));
        //            //            ob = "";
        //            //            if (a7.ToString("X").Length == 1)
        //            //            {
        //            //                ob = "0" + a7.ToString("X");
        //            //            }
        //            //            else
        //            //            {
        //            //                ob = a7.ToString("X");
        //            //            }
        //            //            PT = PT + ob;
        //            //            string mn = dataGridView3.Rows[j].Cells[1].Value.ToString();
        //            //            string mn1 = int.Parse(mn).ToString("X");
        //            //            byte mnn = (byte)(int.Parse(mn1, NumberStyles.HexNumber));
        //            //            ob = "";
        //            //            if (mnn.ToString("X").Length == 1)
        //            //            {
        //            //                ob = "0" + mnn.ToString("X");
        //            //            }
        //            //            else
        //            //            {
        //            //                ob = mnn.ToString("X");
        //            //            }
        //            //            PT = PT + ob;
        //            //            string dd = dataGridView3.Rows[j].Cells[2].Value.ToString();
        //            //            string dd1 = int.Parse(dd).ToString("X");
        //            //            byte ddd = (byte)(int.Parse(dd1, NumberStyles.HexNumber));
        //            //            ob = "";
        //            //            if (ddd.ToString("X").Length == 1)
        //            //            {
        //            //                ob = "0" + ddd.ToString("X");
        //            //            }
        //            //            else
        //            //            {
        //            //                ob = ddd.ToString("X");
        //            //            }
        //            //            PT = PT + ob;
        //            //            string ch5 = "FF";
        //            //            byte a8 = (byte)(int.Parse(ch5, NumberStyles.HexNumber));
        //            //            ob = "";
        //            //            if (a8.ToString("X").Length == 1)
        //            //            {
        //            //                ob = "0" + a8.ToString("X");
        //            //            }
        //            //            else
        //            //            {
        //            //                ob = a8.ToString("X");
        //            //            }
        //            //            PT = PT + ob;
        //            //            ch5 = "FF";
        //            //            byte a9 = (byte)(int.Parse(ch5, NumberStyles.HexNumber));

        //            //            ob = "";
        //            //            if (a9.ToString("X").Length == 1)
        //            //            {
        //            //                ob = "0" + a9.ToString("X");
        //            //            }
        //            //            else
        //            //            {
        //            //                ob = a9.ToString("X");
        //            //            }
        //            //            PT = PT + ob;
        //            //            ch5 = "FF";
        //            //            byte a91 = (byte)(int.Parse(ch5, NumberStyles.HexNumber));

        //            //            ob = "";
        //            //            if (a91.ToString("X").Length == 1)
        //            //            {
        //            //                ob = "0" + a91.ToString("X");
        //            //            }
        //            //            else
        //            //            {
        //            //                ob = a91.ToString("X");
        //            //            }
        //            //            PT = PT + ob;
        //            //            ch5 = "FF";
        //            //            byte a92 = (byte)(int.Parse(ch5, NumberStyles.HexNumber));

        //            //            ob = "";
        //            //            if (a92.ToString("X").Length == 1)
        //            //            {
        //            //                ob = "0" + a92.ToString("X");
        //            //            }
        //            //            else
        //            //            {
        //            //                ob = a92.ToString("X");
        //            //            }
        //            //            PT = PT + ob;
        //            //            string ch6 = "FF";
        //            //            byte a93 = (byte)(int.Parse(ch6, NumberStyles.HexNumber));
        //            //            ob = "";
        //            //            if (a93.ToString("X").Length == 1)
        //            //            {
        //            //                ob = "0" + a93.ToString("X");
        //            //            }
        //            //            else
        //            //            {
        //            //                ob = a93.ToString("X");
        //            //            }
        //            //            PT = PT + ob;
        //            //            byte a94 = 01;
        //            //            ob = "";
        //            //            if (a94.ToString("X").Length == 1)
        //            //            {
        //            //                ob = "0" + a94.ToString("X");
        //            //            }
        //            //            else
        //            //            {
        //            //                ob = a94.ToString("X");
        //            //            }
        //            //            PT = PT + ob;
        //            //            ch6 = "4A";
        //            //            byte a95 = (byte)(int.Parse(ch6, NumberStyles.HexNumber));

        //            //            ob = "";
        //            //            if (a95.ToString("X").Length == 1)
        //            //            {
        //            //                ob = "0" + a95.ToString("X");
        //            //            }
        //            //            else
        //            //            {
        //            //                ob = a95.ToString("X");
        //            //            }
        //            //            PT = PT + ob;
        //            //            byte a96 = 00;
        //            //            ob = "";
        //            //            if (a96.ToString("X").Length == 1)
        //            //            {
        //            //                ob = "0" + a96.ToString("X");
        //            //            }
        //            //            else
        //            //            {
        //            //                ob = a96.ToString("X");
        //            //            }
        //            //            PT = PT + ob;
        //            //            byte a97 = 09;
        //            //            ob = "";
        //            //            if (a97.ToString("X").Length == 1)
        //            //            {
        //            //                ob = "0" + a97.ToString("X");
        //            //            }
        //            //            else
        //            //            {
        //            //                ob = a97.ToString("X");
        //            //            }
        //            //            PT = PT + ob;
        //            //            string we = dataGridView3.Rows[j].Cells[3].Value.ToString();
        //            //            string welen = (Convert.ToInt16(we.Length)).ToString();
        //            //            byte wee = Convert.ToByte(welen);
        //            //            ob = "";
        //            //            if (wee.ToString("X").Length == 1)
        //            //            {
        //            //                ob = "0" + wee.ToString("X");
        //            //            }
        //            //            else
        //            //            {
        //            //                ob = wee.ToString("X");
        //            //            }
        //            //            PT = PT + ob;
        //            //            byte[] bHex2 = Encoding.ASCII.GetBytes(we);
        //            //            for (int h = 0; h < bHex2.Length; h++)
        //            //            {
        //            //                ob = "";
        //            //                if (bHex2[h].ToString("X").Length == 1)
        //            //                {
        //            //                    ob = "0" + bHex2[h].ToString("X");
        //            //                }
        //            //                else
        //            //                {
        //            //                    ob = bHex2[h].ToString("X");
        //            //                }
        //            //                PT = PT + ob;


        //            //            }
        //            //        }

        //            //    }

        //            //}
        //            //else if (setting == "Week Name")
        //            //{

        //            //    Int32 at = 8;
        //            //    string clid = "20";
        //            //    string gg = at.ToString();
        //            //    //   byte atbyte = (byte)(Int32.Parse(gg, NumberStyles.HexNumber) + 1);
        //            //    atbyte = (byte)(Int32.Parse(gg, NumberStyles.HexNumber));
        //            //    string ss = int.Parse(clid).ToString("X");
        //            //    byte clsv = (byte)(Int32.Parse(ss, NumberStyles.HexNumber));

        //            //    string val = "0.0.13.0.0.255";
        //            //    int ind = val.IndexOf(".");
        //            //    // string s = val.Substring(0, ind).ToString("X");
        //            //    string s = int.Parse(val.Substring(0, ind)).ToString("X");
        //            //    byte obs = (byte)(int.Parse(s, NumberStyles.HexNumber));

        //            //    val = val.Remove(0, ind + 1);
        //            //    int ind1 = val.IndexOf(".");
        //            //    string s1 = int.Parse(val.Substring(0, ind1)).ToString("X");
        //            //    byte obs1 = (byte)(int.Parse(s1, NumberStyles.HexNumber));

        //            //    val = val.Remove(0, ind1 + 1);
        //            //    int ind2 = val.IndexOf(".");
        //            //    string s2 = int.Parse(val.Substring(0, ind2)).ToString("X");
        //            //    byte obs2 = (byte)(int.Parse(s2, NumberStyles.HexNumber));

        //            //    val = val.Remove(0, ind2 + 1);
        //            //    int ind3 = val.IndexOf(".");
        //            //    string s3 = int.Parse(val.Substring(0, ind3)).ToString("X");
        //            //    byte obs3 = (byte)(int.Parse(s3, NumberStyles.HexNumber));

        //            //    val = val.Remove(0, ind3 + 1);
        //            //    int ind4 = val.IndexOf(".");
        //            //    string s4 = int.Parse(val.Substring(0, ind4)).ToString("X");
        //            //    byte obs4 = (byte)(int.Parse(s4, NumberStyles.HexNumber));

        //            //    val = val.Remove(0, ind4 + 1);
        //            //    string s5 = int.Parse(val.Substring(0, val.Length)).ToString("X");
        //            //    byte obs5 = (byte)(int.Parse(s5, NumberStyles.HexNumber));
        //            //    string ob, ob1, ob2, ob3, ob4, ob5, attt = "";
        //            //    if (obs.ToString("X").Length == 1)
        //            //    {
        //            //        ob = "0" + obs.ToString("X");
        //            //    }
        //            //    else
        //            //    {
        //            //        ob = obs.ToString("X");
        //            //    }
        //            //    if (obs1.ToString("X").Length == 1)
        //            //    {
        //            //        ob1 = "0" + obs1.ToString("X");
        //            //    }
        //            //    else
        //            //    {
        //            //        ob1 = obs1.ToString("X");
        //            //    }
        //            //    if (obs2.ToString("X").Length == 1)
        //            //    {
        //            //        ob2 = "0" + obs2.ToString("X");
        //            //    }
        //            //    else
        //            //    {
        //            //        ob2 = obs2.ToString("X");
        //            //    }
        //            //    if (obs3.ToString("X").Length == 1)
        //            //    {
        //            //        ob3 = "0" + obs3.ToString("X");
        //            //    }
        //            //    else
        //            //    {
        //            //        ob3 = obs3.ToString("X");
        //            //    }
        //            //    if (obs4.ToString("X").Length == 1)
        //            //    {
        //            //        ob4 = "0" + obs4.ToString("X");
        //            //    }
        //            //    else
        //            //    {
        //            //        ob4 = obs4.ToString("X");
        //            //    }
        //            //    if (obs5.ToString("X").Length == 1)
        //            //    {
        //            //        ob5 = "0" + obs5.ToString("X");
        //            //    }
        //            //    else
        //            //    {
        //            //        ob5 = obs5.ToString("X");
        //            //    }
        //            //    if (atbyte.ToString("X").Length == 1)
        //            //    {
        //            //        attt = "0" + atbyte.ToString("X");
        //            //    }
        //            //    else
        //            //    {
        //            //        attt = atbyte.ToString("X");
        //            //    }
        //            //    PT = "C101C10014" + ob + ob1 + ob2 + ob3 + ob4 + ob5 + attt + "0001";



        //            //    ob = "";
        //            //    //string callen1 = (Convert.ToInt16(comboBox11.SelectedItem.ToString())).ToString();
        //            //    string callen1 = (Convert.ToInt16(dataGridView6.Rows.Count)).ToString();
        //            //    byte a = Convert.ToByte(callen1);
        //            //    if (a.ToString("X").Length == 1)
        //            //    {
        //            //        ob = "0" + a.ToString("X");
        //            //    }
        //            //    PT = PT + ob;
        //            //    for (int j = 0; j < dataGridView6.Rows.Count; j++)
        //            //    {
        //            //        byte a1 = 02;
        //            //        ob = "";
        //            //        if (a1.ToString("X").Length == 1)
        //            //        {
        //            //            ob = "0" + a1.ToString("X");
        //            //        }
        //            //        else
        //            //        {
        //            //            ob = a1.ToString("X");
        //            //        }
        //            //        PT = PT + ob;
        //            //        byte a0 = 08;
        //            //        ob = "";
        //            //        if (a0.ToString("X").Length == 1)
        //            //        {
        //            //            ob = "0" + a0.ToString("X");
        //            //        }
        //            //        else
        //            //        {
        //            //            ob = a0.ToString("X");
        //            //        }
        //            //        PT = PT + ob;
        //            //        byte a2 = 09;
        //            //        ob = "";
        //            //        if (a2.ToString("X").Length == 1)
        //            //        {
        //            //            ob = "0" + a2.ToString("X");
        //            //        }
        //            //        else
        //            //        {
        //            //            ob = a2.ToString("X");
        //            //        }
        //            //        PT = PT + ob;

        //            //        string wen = dataGridView6.Rows[j].Cells[0].Value.ToString();
        //            //        string welenn = (Convert.ToInt16(wen.Length)).ToString();
        //            //        byte ween = Convert.ToByte(welenn);
        //            //        ob = "";
        //            //        if (ween.ToString("X").Length == 1)
        //            //        {
        //            //            ob = "0" + ween.ToString("X");
        //            //        }
        //            //        else
        //            //        {
        //            //            ob = ween.ToString("X");
        //            //        }
        //            //        PT = PT + ob;

        //            //        //weekname

        //            //        byte[] bHex1 = Encoding.ASCII.GetBytes(wen);

        //            //        for (int h = 0; h < bHex1.Length; h++)
        //            //        {
        //            //            ob = "";
        //            //            if (bHex1[h].ToString("X").Length == 1)
        //            //            {
        //            //                ob = "0" + bHex1[h].ToString("X");
        //            //            }
        //            //            else
        //            //            {
        //            //                ob = bHex1[h].ToString("X");
        //            //            }
        //            //            PT = PT + ob;


        //            //        }

        //            //        //1
        //            //        byte w1 = 17;
        //            //        ob = "";
        //            //        if (w1.ToString("X").Length == 1)
        //            //        {
        //            //            ob = "0" + w1.ToString("X");
        //            //        }
        //            //        else
        //            //        {
        //            //            ob = w1.ToString("X");
        //            //        }
        //            //        PT = PT + ob;

        //            //        string hr = dataGridView6.Rows[j].Cells[1].Value.ToString();
        //            //        string ca1 = (Convert.ToInt16(hr)).ToString();
        //            //        byte a3 = Convert.ToByte(ca1);
        //            //        ob = "";
        //            //        if (a3.ToString("X").Length == 1)
        //            //        {
        //            //            ob = "0" + a3.ToString("X");
        //            //        }
        //            //        else
        //            //        {
        //            //            ob = a3.ToString("X");
        //            //        }

        //            //        PT = PT + ob;
        //            //        //2
        //            //        byte w = 17;
        //            //        ob = "";
        //            //        if (w.ToString("X").Length == 1)
        //            //        {
        //            //            ob = "0" + w.ToString("X");
        //            //        }
        //            //        else
        //            //        {
        //            //            ob = w.ToString("X");
        //            //        }
        //            //        PT = PT + ob;

        //            //        hr = dataGridView6.Rows[j].Cells[2].Value.ToString();
        //            //        ca1 = (Convert.ToInt16(hr)).ToString();
        //            //        a3 = Convert.ToByte(ca1);
        //            //        ob = "";
        //            //        if (a3.ToString("X").Length == 1)
        //            //        {
        //            //            ob = "0" + a3.ToString("X");
        //            //        }
        //            //        else
        //            //        {
        //            //            ob = a3.ToString("X");
        //            //        }

        //            //        PT = PT + ob;
        //            //        //3
        //            //        w = 17;
        //            //        ob = "";
        //            //        if (w.ToString("X").Length == 1)
        //            //        {
        //            //            ob = "0" + w.ToString("X");
        //            //        }
        //            //        else
        //            //        {
        //            //            ob = w.ToString("X");
        //            //        }
        //            //        PT = PT + ob;

        //            //        hr = dataGridView6.Rows[j].Cells[3].Value.ToString();
        //            //        ca1 = (Convert.ToInt16(hr)).ToString();
        //            //        a3 = Convert.ToByte(ca1);
        //            //        ob = "";
        //            //        if (a3.ToString("X").Length == 1)
        //            //        {
        //            //            ob = "0" + a3.ToString("X");
        //            //        }
        //            //        else
        //            //        {
        //            //            ob = a3.ToString("X");
        //            //        }

        //            //        PT = PT + ob;
        //            //        //4
        //            //        w = 17;
        //            //        ob = "";
        //            //        if (w.ToString("X").Length == 1)
        //            //        {
        //            //            ob = "0" + w.ToString("X");
        //            //        }
        //            //        else
        //            //        {
        //            //            ob = w.ToString("X");
        //            //        }
        //            //        PT = PT + ob;

        //            //        hr = dataGridView6.Rows[j].Cells[4].Value.ToString();
        //            //        ca1 = (Convert.ToInt16(hr)).ToString();
        //            //        a3 = Convert.ToByte(ca1);
        //            //        ob = "";
        //            //        if (a3.ToString("X").Length == 1)
        //            //        {
        //            //            ob = "0" + a3.ToString("X");
        //            //        }
        //            //        else
        //            //        {
        //            //            ob = a3.ToString("X");
        //            //        }

        //            //        PT = PT + ob;
        //            //        //5
        //            //        w = 17;
        //            //        ob = "";
        //            //        if (w.ToString("X").Length == 1)
        //            //        {
        //            //            ob = "0" + w.ToString("X");
        //            //        }
        //            //        else
        //            //        {
        //            //            ob = w.ToString("X");
        //            //        }
        //            //        PT = PT + ob;

        //            //        hr = dataGridView6.Rows[j].Cells[5].Value.ToString();
        //            //        ca1 = (Convert.ToInt16(hr)).ToString();
        //            //        a3 = Convert.ToByte(ca1);
        //            //        ob = "";
        //            //        if (a3.ToString("X").Length == 1)
        //            //        {
        //            //            ob = "0" + a3.ToString("X");
        //            //        }
        //            //        else
        //            //        {
        //            //            ob = a3.ToString("X");
        //            //        }

        //            //        PT = PT + ob;
        //            //        //6
        //            //        w = 17;
        //            //        ob = "";
        //            //        if (w.ToString("X").Length == 1)
        //            //        {
        //            //            ob = "0" + w.ToString("X");
        //            //        }
        //            //        else
        //            //        {
        //            //            ob = w.ToString("X");
        //            //        }
        //            //        PT = PT + ob;

        //            //        hr = dataGridView6.Rows[j].Cells[6].Value.ToString();
        //            //        ca1 = (Convert.ToInt16(hr)).ToString();
        //            //        a3 = Convert.ToByte(ca1);
        //            //        ob = "";
        //            //        if (a3.ToString("X").Length == 1)
        //            //        {
        //            //            ob = "0" + a3.ToString("X");
        //            //        }
        //            //        else
        //            //        {
        //            //            ob = a3.ToString("X");
        //            //        }

        //            //        PT = PT + ob;
        //            //        //7
        //            //        w = 17;
        //            //        ob = "";
        //            //        if (w.ToString("X").Length == 1)
        //            //        {
        //            //            ob = "0" + w.ToString("X");
        //            //        }
        //            //        else
        //            //        {
        //            //            ob = w.ToString("X");
        //            //        }
        //            //        PT = PT + ob;

        //            //        hr = dataGridView6.Rows[j].Cells[7].Value.ToString();
        //            //        ca1 = (Convert.ToInt16(hr)).ToString();
        //            //        a3 = Convert.ToByte(ca1);
        //            //        ob = "";
        //            //        if (a3.ToString("X").Length == 1)
        //            //        {
        //            //            ob = "0" + a3.ToString("X");
        //            //        }
        //            //        else
        //            //        {
        //            //            ob = a3.ToString("X");
        //            //        }

        //            //        PT = PT + ob;

        //            //    }

        //            //}
        //            byte[] key1 = new byte[0];
        //            byte[] nonce = new byte[0];
        //            byte[] aad = new byte[0];
        //            byte[] ciphertext = new byte[0];
        //            byte[] tag = new byte[0];
        //            key1 = HexStringToByteArray(K);

        //            nonce = HexStringToByteArray(IV);
        //            aad = HexStringToByteArray(AAD);

        //            ciphertext = Encrypt(PT, key1, nonce, aad, out tag);
        //            string ctResult = ByteArrayToHexString(ciphertext);
        //            ctResult = ctResult.Substring(0, PT.Length);
        //            string tResult = ByteArrayToHexString(tag);

        //            if (ctResult.Length <= 200)
        //            {

        //                gncmd = new byte[] { 0x00, 0x01, 0x00, 0x30, 0x00, 0x01, 0x00, 0x20, 0xC9, 0x1E, 0x30, in1, in2, in3, in4 };
        //            }
        //            //else if (ctResult.Length > 200 && ctResult.Length <= 500)
        //            else if (ctResult.Length > 200 && ctResult.Length <= 500)
        //            {


        //                gncmd = new byte[] { 0x00, 0x01, 0x00, 0x30, 0x00, 0x01, 0x00, 0x20, 0xC9, 0x81, 0x1E, 0x30, in1, in2, in3, in4 };
        //            }
        //            else if (ctResult.Length > 500)
        //            {


        //                gncmd = new byte[] { 0x00, 0x01, 0x00, 0x30, 0x00, 0x01, 0x00, 0x20, 0xC9, 0x82, 0x00, 0x1E, 0x30, in1, in2, in3, in4 };
        //            }

        //            for (int r = 0; r < ctResult.Length;)
        //            {
        //                byte PASS111 = Convert.ToByte(ctResult.Substring(r, 2), 16);
        //                Array.Resize(ref gncmd, gncmd.Length + 1);
        //                gncmd[gncmd.Length - 1] = PASS111;
        //                r = r + 2;
        //                ///190, 016, 004, 014, 001, 000, 000, 000, 006, 095, 031, 004, 000, 000, 184, 031, 255, 255, 000, 000, 126
        //            }
        //            for (int r = 0; r < tResult.Length - 8;)
        //            {
        //                byte PASS111 = Convert.ToByte(tResult.Substring(r, 2), 16);
        //                Array.Resize(ref gncmd, gncmd.Length + 1);
        //                gncmd[gncmd.Length - 1] = PASS111;
        //                r = r + 2;
        //                ///190, 016, 004, 014, 001, 000, 000, 000, 006, 095, 031, 004, 000, 000, 184, 031, 255, 255, 000, 000, 126

        //            }


        //            if (ctResult.Length <= 200)
        //            {
        //                Int32 tln = gncmd.Length - 8;
        //                gncmd[7] = (byte)tln;
        //                tln = gncmd.Length - 10;
        //                gncmd[9] = (byte)tln;

        //            }
        //            else if (ctResult.Length > 200 && ctResult.Length <= 500)
        //            {
        //                // gncmd = new byte[] { 0x00, 0x01, 0x00, 0x30, 0x00, 0x01, 0x00, 0x81, 0x20, 0xC9, 0x81, 0x1E, 0x30, in1, in2, in3, in4 };
        //                Int32 tln = gncmd.Length - 8;
        //                gncmd[7] = (byte)tln;
        //                tln = gncmd.Length - 11;
        //                gncmd[10] = (byte)tln;


        //            }
        //            else if (ctResult.Length > 500)
        //            {
        //                // gncmd = new byte[] { 0x00, 0x01, 0x00, 0x30, 0x00, 0x01, 0x00, 0x81, 0x00, 0x20, 0xC9, 0x82, 0x00, 0x1E, 0x30, in1, in2, in3, in4 };
        //                Int32 l1 = gncmd.Length - 8;

        //                byte[] gg2 = BitConverter.GetBytes((ushort)l1);
        //                string hh2 = "0" + gg2[1].ToString();

        //                byte cmdlen1 = (byte)(int.Parse(hh2, NumberStyles.HexNumber));
        //                gncmd[6] = cmdlen1;
        //                gncmd[7] = gg2[0];
        //                l1 = gncmd.Length - 12;
        //                byte[] gg21 = BitConverter.GetBytes((ushort)l1);

        //                gncmd[10] = gg21[1];
        //                gncmd[11] = gg21[0];

        //            }


        //            //Int32 tln = gncmd.Length - 8;
        //            //gncmd[7] = (byte)tln;
        //            //tln = gncmd.Length - 10;
        //            //gncmd[9] = (byte)tln;
        //            connection.Send(gncmd);
        //            newline = true;
        //            int bytes = gncmd.Length;

        //            byte[] comBuffer = new byte[bytes];
        //            Array.Copy(gncmd, comBuffer, gncmd.Length);

        //            connection.ReceiveTimeout = 10000;
        //            dl = 2000;

        //            WaitNSeconds(dl);
        //            try
        //            {

        //                int hh = connection.Receive(recivbuf);

        //                if (recivbuf.Length != 0)
        //                {
        //                    for (int i = 0; i < hh; i++)
        //                    {
        //                        string data = int.Parse(recivbuf[i].ToString()).ToString("X");
        //                        if (data.Length == 1)
        //                            data = "0" + data;
        //                        Array.Resize(ref rcvArray1, rcvArray1.Length + 1);
        //                        rcvArray1[rcvArray1.Length - 1] = data;
        //                        chckdata = chckdata + data;
        //                        if (realdata && rcvArray.Length == 3 && data == "FF")
        //                        {
        //                            rcvArray = new string[0];
        //                            chckdata = "";
        //                            realdata = false;
        //                        }


        //                        if (realdata)
        //                        {
        //                            Array.Resize(ref rcvArray, rcvArray.Length + 1);
        //                            rcvArray[rcvArray.Length - 1] = data;
        //                        }
        //                        else if (chckdata.Length == 16 && chckdata.Contains("00010001003000"))
        //                        {
        //                            string pay = chckdata.Substring(12, 4);

        //                            Int32 ftday = (Int32.Parse(pay.Substring(2, 2), NumberStyles.HexNumber));
        //                            string SupportedParaInBin = Convert.ToString(Convert.ToInt16(pay.Substring(2, 2), 16), 2);
        //                            if (SupportedParaInBin.Length < 8)
        //                            {
        //                                int zr = 8 - SupportedParaInBin.Length;
        //                                for (int r = 0; r < zr; r++)
        //                                {
        //                                    SupportedParaInBin = "0" + SupportedParaInBin;
        //                                }
        //                            }
        //                            string SupportedParaInBin1 = Convert.ToString(Convert.ToInt16(pay.Substring(0, 2), 16), 2);

        //                            string allst = SupportedParaInBin;
        //                            string myhex = Convert.ToString(Convert.ToInt32(allst, 2), 16);
        //                            Int32 ftday1 = (Int32.Parse(myhex, NumberStyles.HexNumber));

        //                            payload = ftday1;

        //                            realdata = true;


        //                        }

        //                        if (realdata == true && rcvArray1.Length == payload + 8)
        //                        //  if (rcvArray.Length == payload + 13)
        //                        {
        //                            dwnldsuccess = true;
        //                            //  attemp = 0;

        //                        }
        //                    }
        //                }
        //            }
        //            catch (TimeoutException o)
        //            {

        //                // MessageBox.Show("ERROR");
        //                //  serialPort1.Close();
        //                newline = true;
        //                StrInTextBox = "Downloading failed..";

        //            }
        //            if (dwnldsuccess == true)
        //            {
        //                byte[] bytesa = new byte[rcvArray1.Length];
        //                for (int i = 0; i < rcvArray1.Length; i++)
        //                {
        //                    bytesa[i] = (byte)Int32.Parse(rcvArray1[i], System.Globalization.NumberStyles.HexNumber);
        //                }
        //                //  bytesa = Array.ConvertAll(rcvArray, Byte.Parse);
        //                int g = 3;

        //                string SupportedParaInBin = Convert.ToString(Convert.ToInt32(rcvArray1[g], 16), 2);
        //                while (SupportedParaInBin.Length < 8)
        //                    SupportedParaInBin = "0" + SupportedParaInBin;
        //                if (SupportedParaInBin.Substring(SupportedParaInBin.Length - 1, 1) == "0")
        //                {
        //                    desadd = desadd + 1;
        //                    SupportedParaInBin = Convert.ToString(Convert.ToInt32(rcvArray1[g + 1], 16), 2);
        //                    while (SupportedParaInBin.Length < 8)
        //                        SupportedParaInBin = "0" + SupportedParaInBin;
        //                    if (SupportedParaInBin.Substring(SupportedParaInBin.Length - 1, 1) == "0")
        //                    {
        //                        desadd = desadd + 1;
        //                        SupportedParaInBin = Convert.ToString(Convert.ToInt32(rcvArray1[g + 2], 16), 2);
        //                        while (SupportedParaInBin.Length < 8)
        //                            SupportedParaInBin = "0" + SupportedParaInBin;
        //                        if (SupportedParaInBin.Substring(SupportedParaInBin.Length - 1, 1) == "0")
        //                        {
        //                            desadd = desadd + 1;
        //                            SupportedParaInBin = Convert.ToString(Convert.ToInt32(rcvArray1[g + 3], 16), 2);
        //                            while (SupportedParaInBin.Length < 8)
        //                                SupportedParaInBin = "0" + SupportedParaInBin;
        //                            if (SupportedParaInBin.Substring(SupportedParaInBin.Length - 1, 1) == "0")
        //                            {
        //                                desadd = desadd + 1;
        //                            }
        //                            else
        //                            {
        //                                SupportedParaInBin = Convert.ToString(Convert.ToInt32(rcvArray1[g + 4], 16), 2);
        //                                while (SupportedParaInBin.Length < 8)
        //                                    SupportedParaInBin = "0" + SupportedParaInBin;

        //                            }
        //                        }
        //                    }
        //                    else
        //                    {

        //                    }

        //                }
        //                else
        //                {
        //                    SupportedParaInBin = Convert.ToString(Convert.ToInt32(rcvArray1[g + 1], 16), 2);
        //                    while (SupportedParaInBin.Length < 8)
        //                        SupportedParaInBin = "0" + SupportedParaInBin;
        //                    if (SupportedParaInBin.Substring(SupportedParaInBin.Length - 1, 1) == "0")
        //                    {
        //                        soradd = soradd + 1;
        //                        SupportedParaInBin = Convert.ToString(Convert.ToInt32(rcvArray1[g + 2], 16), 2);
        //                        while (SupportedParaInBin.Length < 8)
        //                            SupportedParaInBin = "0" + SupportedParaInBin;
        //                        if (SupportedParaInBin.Substring(SupportedParaInBin.Length - 1, 1) == "0")
        //                        {
        //                            soradd = soradd + 1;
        //                            SupportedParaInBin = Convert.ToString(Convert.ToInt32(rcvArray1[g + 3], 16), 2);
        //                            while (SupportedParaInBin.Length < 8)
        //                                SupportedParaInBin = "0" + SupportedParaInBin;
        //                            if (SupportedParaInBin.Substring(SupportedParaInBin.Length - 1, 1) == "0")
        //                            {
        //                                soradd = soradd + 1;
        //                                SupportedParaInBin = Convert.ToString(Convert.ToInt32(rcvArray1[g + 4], 16), 2);
        //                                while (SupportedParaInBin.Length < 8)
        //                                    SupportedParaInBin = "0" + SupportedParaInBin;
        //                            }
        //                        }
        //                    }
        //                }

        //                byte cm = 1;
        //                //  bytesa = Array.ConvertAll(rcvArray, Byte.Parse);
        //                //  hcs_cal(bytesa, cm);
        //                //  fcs_cal(bytesa, cm);
        //                if (bytesa[6].ToString("X") == rcvArray1[6] && bytesa[7].ToString("X") == rcvArray1[7] && bytesa[bytesa.Length - 3].ToString("X") == rcvArray1[rcvArray1.Length - 3] && bytesa[bytesa.Length - 2].ToString("X") == rcvArray1[rcvArray1.Length - 2])
        //                {

        //                }
        //                else
        //                {

        //                }
        //                // }
        //                if (rcvArray1.Length != 0 && dwnldsuccess == true)
        //                {
        //                    string[] rcv = new string[0];
        //                    Array.Resize(ref rcv, rcvArray1.Length);
        //                    Array.Copy(rcvArray1, rcv, rcvArray1.Length);
        //                    string chlastdata = "";

        //                    chlastdata = chckdata;

        //                    if (chlastdata.Substring(18, 2) == "82")
        //                    {
        //                        rcvArray1 = new string[0];
        //                        Array.Resize(ref rcvArray1, 17);

        //                        Array.Copy(rcv, rcvArray1, 17);
        //                        chlastdata = chlastdata.Remove(0, 24);
        //                        chckdata = chckdata.Remove(34, chckdata.Length - 34);
        //                    }
        //                    else if (chlastdata.Substring(18, 2) == "81")
        //                    {
        //                        rcvArray1 = new string[0];
        //                        Array.Resize(ref rcvArray1, 16);

        //                        Array.Copy(rcv, rcvArray1, 16);
        //                        chlastdata = chlastdata.Remove(0, 22);
        //                        chckdata = chckdata.Remove(32, chckdata.Length - 32);
        //                    }
        //                    else
        //                    {
        //                        rcvArray1 = new string[0];
        //                        Array.Resize(ref rcvArray1, 15);

        //                        Array.Copy(rcv, rcvArray1, 15);
        //                        chlastdata = chlastdata.Remove(0, 20);
        //                        chckdata = chckdata.Remove(30, chckdata.Length - 30);
        //                    }
        //                    string enformat = chlastdata.Substring(0, 2);
        //                    //  string in
        //                    hexValue = chlastdata.Substring(2, 8);
        //                    chlastdata = chlastdata.Remove(0, 10);

        //                    if (hexValue.Length < 8)
        //                    {
        //                        int ln = 8 - hexValue.Length;
        //                        for (int y = 0; y < ln; y++)
        //                        {
        //                            hexValue = "0" + hexValue;
        //                        }
        //                    }
        //                    //  Invcounter++;
        //                    in1 = Convert.ToByte(hexValue.Substring(0, 2), 16);
        //                    in2 = Convert.ToByte(hexValue.Substring(2, 2), 16);
        //                    in3 = Convert.ToByte(hexValue.Substring(4, 2), 16);
        //                    in4 = Convert.ToByte(hexValue.Substring(6, 2), 16);
        //                    PT = chlastdata;


        //                    K = "5245535F556E69636173744173736330";
        //                    // IV = "414C4C3030303030" + hexValue;///ALL
        //                    IV = Title + hexValue;///ALL
        //                    AAD = "305245535F556E69636173744173736330";
        //                    K = hexek;
        //                    AAD = "30" + hexek;


        //                    key1 = new byte[0];
        //                    nonce = new byte[0];
        //                    aad = new byte[0];
        //                    ciphertext = new byte[0];
        //                    tag = new byte[0];
        //                    key1 = HexStringToByteArray(K);

        //                    nonce = HexStringToByteArray(IV);
        //                    aad = HexStringToByteArray(AAD);

        //                    ciphertext = Encrypt(PT, key1, nonce, aad, out tag);
        //                    ctResult = ByteArrayToHexString(ciphertext);
        //                    ctResult = ctResult.Substring(0, PT.Length);
        //                    tResult = ByteArrayToHexString(tag);

        //                    // ctResult = ctResult.Remove(0, 8);
        //                    ctResult = ctResult.Substring(6, 2);
        //                    newline = true;

        //                    newline = true;
        //                    //  NoIPV6di();
        //                    //  disconnt();
        //                    if (ctResult == "00")
        //                    {
        //                        MessageBox.Show("Setting Completed");
        //                    }
        //                    else
        //                    {
        //                        MessageBox.Show("Setting Failed..");
        //                    }


        //                }
        //            }
        //        }
        //        else
        //        {
        //            newline = true;
        //            MessageBox.Show("Downloading failed..");

        //        }
        //        if (scon == true)
        //        {
        //            // NoIPV6di();
        //            IPV6di();
        //        }

        //    }
        //    catch (Exception o)
        //    {
        //        MessageBox.Show("Downloading failed..");
        //    }
        //    timeack = true;
        //}
        bool timeack = true;
        public void IPV6di()
        {
            try
            {
                string[] rcvArray1 = new string[0];
                int attemp = 0;
                bool dwnldsuccess = false, realdata = false;
                string chckdata = "";
                byte checksum = 0;
                string ch;
                byte[] gncmd = new byte[0];


                string hexValue = Invcounter.ToString("X");
                if (hexValue.Length < 8)
                {
                    int ln = 8 - hexValue.Length;
                    for (int y = 0; y < ln; y++)
                    {
                        hexValue = "0" + hexValue;
                    }
                }
                Invcounter++;
                byte in1 = Convert.ToByte(hexValue.Substring(0, 2), 16);
                byte in2 = Convert.ToByte(hexValue.Substring(2, 2), 16);
                byte in3 = Convert.ToByte(hexValue.Substring(4, 2), 16);
                byte in4 = Convert.ToByte(hexValue.Substring(6, 2), 16);
                Chilkat.Global glob = new Chilkat.Global();
                bool success1 = glob.UnlockBundle("Anything for 30-day trial");
                if (success1 != true)
                {

                }
                gncmd = new byte[] { 0, 1, 0, 48, 0, 1, 0, 0, 098, 028, 128, 001, 000, 190, 035, 004, 033, 033, 031, 048, in1, in2, in3, in4 };


                string AAD = "304145575F556E69636173744173736331";
                string IV = "52454E3030303030" + hexValue;//REN000
                string K = hexek;
                AAD = "30" + hexek;
                // string PT = "01000000065F1F040040B81FFFFF";
                string PT = "01000000065F1F040000181DFFFF";

                byte[] key1 = new byte[0];
                byte[] nonce = new byte[0];
                byte[] aad = new byte[0];
                byte[] ciphertext = new byte[0];
                byte[] tag = new byte[0];
                key1 = HexStringToByteArray(K);

                nonce = HexStringToByteArray(IV);
                aad = HexStringToByteArray(AAD);

                ciphertext = Encrypt(PT, key1, nonce, aad, out tag);
                string ctResult = ByteArrayToHexString(ciphertext);
                ctResult = ctResult.Substring(0, PT.Length);
                string tResult = ByteArrayToHexString(tag);

                for (int r = 0; r < ctResult.Length;)
                {
                    byte PASS111 = Convert.ToByte(ctResult.Substring(r, 2), 16);
                    Array.Resize(ref gncmd, gncmd.Length + 1);
                    gncmd[gncmd.Length - 1] = PASS111;
                    r = r + 2;
                    ///190, 016, 004, 014, 001, 000, 000, 000, 006, 095, 031, 004, 000, 000, 184, 031, 255, 255, 000, 000, 126
                }
                for (int r = 0; r < tResult.Length - 8;)
                {
                    byte PASS111 = Convert.ToByte(tResult.Substring(r, 2), 16);
                    Array.Resize(ref gncmd, gncmd.Length + 1);
                    gncmd[gncmd.Length - 1] = PASS111;
                    r = r + 2;
                    ///190, 016, 004, 014, 001, 000, 000, 000, 006, 095, 031, 004, 000, 000, 184, 031, 255, 255, 000, 000, 126
                }

                Int32 tln = gncmd.Length - 8;
                gncmd[7] = (byte)tln;



                string[] rcvArray = new string[0];

                int payload = 0;
                connection.Send(gncmd);

                newline = true;
                int bytes = gncmd.Length;

                byte[] comBuffer = new byte[bytes];


                Array.Copy(gncmd, comBuffer, gncmd.Length);

                //  textBox2.ForeColor = Color.Red;
                connection.ReceiveTimeout = 10000;


                try
                {
                    // int hh = tc.Client.Receive(recivbuf);
                    int hh = connection.Receive(recivbuf);
                    if (recivbuf.Length != 0)
                    {
                        for (int i = 0; i <= hh; i++)
                        {
                            string data = int.Parse(recivbuf[i].ToString()).ToString("X");

                            if (data.Length == 1)
                                data = "0" + data;
                            Array.Resize(ref rcvArray1, rcvArray1.Length + 1);
                            rcvArray1[rcvArray1.Length - 1] = data;
                            chckdata = chckdata + data;
                            if (realdata && rcvArray.Length == 3 && data == "FF")
                            {
                                rcvArray = new string[0];
                                chckdata = "";
                                realdata = false;
                            }

                            if (realdata)
                            {
                                Array.Resize(ref rcvArray, rcvArray.Length + 1);
                                rcvArray[rcvArray.Length - 1] = data;
                            }
                            else if (chckdata.Length == 16 && chckdata.Contains("000100010020"))
                            {
                                string pay = chckdata.Substring(12, 4);

                                Int32 ftday = (Int32.Parse(pay.Substring(2, 2), NumberStyles.HexNumber));
                                string SupportedParaInBin = Convert.ToString(Convert.ToInt16(pay.Substring(2, 2), 16), 2);
                                if (SupportedParaInBin.Length < 8)
                                {
                                    int zr = 8 - SupportedParaInBin.Length;
                                    for (int r = 0; r < zr; r++)
                                    {
                                        SupportedParaInBin = "0" + SupportedParaInBin;
                                    }
                                }
                                string SupportedParaInBin1 = Convert.ToString(Convert.ToInt16(pay.Substring(0, 2), 16), 2);
                                //  string g1 = SupportedParaInBin1.Remove(0, 5);
                                string allst = SupportedParaInBin;
                                string myhex = Convert.ToString(Convert.ToInt32(allst, 2), 16);
                                Int32 ftday1 = (Int32.Parse(myhex, NumberStyles.HexNumber));

                                payload = ftday1;

                                Array.Resize(ref rcvArray, rcvArray.Length + 3);

                                rcvArray[rcvArray.Length - 3] = chckdata.Substring(chckdata.Length - 6, 2);
                                rcvArray[rcvArray.Length - 2] = chckdata.Substring(chckdata.Length - 4, 2);
                                rcvArray[rcvArray.Length - 1] = chckdata.Substring(chckdata.Length - 2, 2);
                                realdata = true;

                            }
                            if (realdata == true && rcvArray.Length == payload + 1)
                            {
                                dwnldsuccess = true;


                            }

                        }
                    }

                }
                catch (TimeoutException o)
                {
                    //  File.AppendAllText(Error_TextfileName, Convert.ToString(o) + "\r\n");
                    attemp++;
                    dwnldsuccess = false;


                    newline = true;

                    checkcosem = false;
                }

                // }
                if (dwnldsuccess == true)
                {
                    byte[] bytesa = new byte[rcvArray1.Length];

                    byte cm = 1;

                    if (rcvArray1.Length != 0 && dwnldsuccess == true)
                    {
                        //button2.Enabled = true;
                        newline = true;
                        StrInTextBox = "Received UA frame  - ...(OK)";



                        checkcosem = true;

                        newline = true;

                        int bytes1 = rcvArray1.Length;
                        StrInTextBox = "";

                        string[] comBuffer1 = new string[bytes1];

                        Array.Copy(rcvArray1, comBuffer1, rcvArray1.Length);

                        for (int r = 0; r < comBuffer1.Length; r++)
                        {
                            StrInTextBox = StrInTextBox + " " + comBuffer1[r];
                        }
                        //  textBox2.ForeColor = Color.Red;



                    }

                }
            }
            catch (Exception o)
            {
                MessageBox.Show("Connection Is disconnected..");
            }

        }
    }
}

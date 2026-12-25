using System;
using System.Windows.Forms;
using System.IO.Ports;
using System.IO;
using System.Globalization;
using System.Configuration;
using System.Data;
using System.Data.OleDb;


namespace dlsm
{
    public partial class display : Form
    {
        public display()
        {
            InitializeComponent();
        }

        private void radioButton1_CheckedChanged(object sender, EventArgs e)
        {
            dataGridView1.DataSource = null;
            dataGridView1.Rows.Clear();
            dataGridView1.Columns.Clear();
            dataGridView1.Refresh();
        }
        private void radioButton2_CheckedChanged(object sender, EventArgs e)
        {
            dataGridView1.DataSource = null;
            dataGridView1.Rows.Clear();
            dataGridView1.Refresh();
        }
        private void Form1_Load(object sender, EventArgs e)
        {
            string[] ports = SerialPort.GetPortNames();

            foreach (string port in ports)
            {
                comboBox2.Items.Add(port);
            }
        }
        private void comboBox1_SelectedIndexChanged(object sender, EventArgs e)
        {
        
            if (radioButton1.Checked == true)
            {
                if (comboBox1.SelectedIndex == 0)
                {
                    string[] row1 = new string[] { "Real Time Clock (Date and Time)" };
                    string[] row2 = new string[] { "Cumulative Energy kWh(I)" };
                    string[] row3 = new string[] { "Cumulative Energy kVAh(I)" };
                    string[] row4 = new string[] { "H1 Average PF" };
                    string[] row5 = new string[] { "Maximum Demand - kW(I)" };
                    string[] row6 = new string[] { "H1 Maximum Demand - kW(I)" };
                    string[] row7 = new string[] { "VOLTAGE(Vr)" };
                    string[] row8 = new string[] { "VOLTAGE(Vy)" };
                    string[] row9 = new string[] { "VOLTAGE(Vb)" };
                    string[] row10 = new string[] { "CURRENT(Ir)" };
                    string[] row11 = new string[] { "CURRENT(Iy)" };
                    string[] row12 = new string[] { "CURRENT(Ib)" };
                    string[] row13 = new string[] { "Power Factor" };
                    object[] rows = new object[] { row1, row2, row3, row4, row5, row6, row7, row8, row9, row10, row11, row12, row13 };
                  
                    DataTable dt11 = new DataTable();

                    
                    dt11.Columns.Add("Parameter");
                
                    DataRow dt11row = dt11.NewRow();
                    foreach (string[] rowArray in rows)
                    {
                      
                        dt11.Rows.Add(rowArray);
                    }
                    dataGridView3.DataSource = dt11;
                  
                }
                else if (comboBox1.SelectedIndex == 1)
                {
                    string[] row1 = new string[] { "MeterSerialNo" };
                    string[] row2 = new string[] { "Real Time Clock (Date and Time)" };
                    string[] row3 = new string[] { "Phase Sequence check" };
                    string[] row4 = new string[] { "VOLTAGE(Vr)" };
                    string[] row5 = new string[] { "VOLTAGE(Vy)" };
                    string[] row6 = new string[] { "VOLTAGE(Vb)" };
                    string[] row7 = new string[] { "CURRENT(Ir)" };
                    string[] row8 = new string[] { "CURRENT(Iy)" };
                    string[] row9 = new string[] { "CURRENT(Ib)" };
                    string[] row10 = new string[] { "Neutral Current" };
                    string[] row11 = new string[] { "SIGNED PF(R-PHASE)" };
                    string[] row12 = new string[] { "SIGNED PF(Y-PHASE)" };
                    string[] row13 = new string[] { "SIGNED PF(B-PHASE)" };
                    string[] row14 = new string[] { "Power Factor" };
                    string[] row15 = new string[] { "Frequency" };
                    string[] row16 = new string[] { "R-Ph Active Power" };
                    string[] row17 = new string[] { "Y-Ph Active Power" };
                    string[] row18 = new string[] { "B-Ph Active Power" };
                    string[] row19 = new string[] { "Active Power" };
                    string[] row20 = new string[] { "Apparent Power" };
                    string[] row21 = new string[] { "Rising Demand Elapsed time" };
                    string[] row22 = new string[] { "Maximum Demand - kW(I" };
                    string[] row23 = new string[] { "H1 Maximum Demand - kW(I)" };
                    string[] row24 = new string[] { "H1 MD kW -Date & Time(I)" };
                    string[] row25 = new string[] { "Average Power Factor for Billing Period" };
                    string[] row26 = new string[] { "Cumulative Energy kWh(I)" };
                    string[] row27 = new string[] { "Cumulative Energy kWh-TZ1(I)" };
                    string[] row28 = new string[] { "Cumulative Energy kWh-TZ2(I)" };
                    string[] row29 = new string[] { "Cumulative Energy kWh-TZ3(I)" };
                    string[] row30 = new string[] { "Cumulative Energy kWh-TZ4(I)" };
                    string[] row31 = new string[] { "Cumulative Energy kWh-TZ5(I)" };
                    string[] row32 = new string[] { "Cumulative Energy kVAh(I)" };
                    string[] row33 = new string[] { "CUMM ENERGY KVARH Lag(I)" };
                    string[] row34 = new string[] { "CUMM ENERGY KVARH LEAD(I)" };
                    string[] row35 = new string[] { "MD" };
                    string[] row36 = new string[] { "MD Reset Count" };
                    string[] row37 = new string[] { "H1 Total power on time" };
                    string[] row38 = new string[] { "Total power on time" };
                    string[] row39 = new string[] { "H1 Cumulative Energy kWh(I)" };
                    string[] row40 = new string[] { "H1 Cumulative Energy kWh-TZ1(I)" };
                    string[] row41 = new string[] { "H1 Cumulative Energy kWh-TZ2(I)" };
                    string[] row42 = new string[] { "H1 Cumulative Energy kWh-TZ3(I)" };
                    string[] row43 = new string[] { "H1 Cumulative Energy kWh-TZ4(I)" };
                    string[] row44 = new string[] { "H1 Cumulative Energy kWh-TZ5(I)" };
                    string[] row45 = new string[] { "H1 Cumulative Energy kVAh(I)" };
                    string[] row46 = new string[] { "H1 Average Power Factor for Billing Period" };
                    string[] row47 = new string[] { "H2 Cumulative Energy kWh(I)" };
                    string[] row48 = new string[] { "H2 Cumulative Energy kVAh(I)" };
                    string[] row49 = new string[] { "H2 Average Power Factor for Billing Period" };
                    string[] row50 = new string[] { "H2 Maximum Demand - kW(I)" };
                    string[] row51 = new string[] { "H2 Total power on time" };
                    string[] row52 = new string[] { "Tamper Data" };
                    string[] row53 = new string[] { "Magnetic Indication" };
                    string[] row54 = new string[] { "MD Reset date" };
                    string[] row55 = new string[] { "MD Reset Time" };
                    object[] rows = new object[] { row1, row2, row3, row4, row5, row6, row7, row8, row9, row10, row11, row12, row13,
                    row14, row15, row16, row17, row18, row19, row20, row21, row22, row23, row24, row25, row26,
                    row27, row28, row29, row30, row31, row32, row33, row34, row35, row36, row37, row38, row39,
                    row39, row40, row41, row42, row43, row44, row45, row46, row47, row48, row49, row50, row51 ,row52,row53,row54,row55};
                  
                    DataTable dt11 = new DataTable();


                    dt11.Columns.Add("Parameter");

                    DataRow dt11row = dt11.NewRow();
                    foreach (string[] rowArray in rows)
                    {

                        dt11.Rows.Add(rowArray);
                    }
                    dataGridView3.DataSource = dt11;
                }
            }
            else if (radioButton2.Checked == true)
            {
                if (comboBox1.SelectedIndex == 0)
                {
                    dataGridView1.ColumnCount = 1;
                    dataGridView1.ColumnHeadersVisible = true;
                    DataGridViewCellStyle columnHeaderStyle = new DataGridViewCellStyle();
                    dataGridView1.ColumnHeadersDefaultCellStyle = columnHeaderStyle;
                    dataGridView1.Columns[0].Name = "MODES";
                    string[] row1 = new string[] { "MeterSerialNo" };
                    string[] row2 = new string[] { "Real Time Clock (Date and Time)" };
                    string[] row3 = new string[] { "Cumulative Energy kWh(I)" };
                    string[] row4 = new string[] { "Cumulative Energy kWh(E)" };
                    string[] row5 = new string[] { "Cumulative Net kWh" };
                    string[] row6 = new string[] { "Cumulative Energy kVAh(I)" };
                    string[] row7 = new string[] { "Cumulative Energy kVAh(E)" };
                    string[] row8 = new string[] { "Average PF(I)" };
                    string[] row9 = new string[] { "Average PF(E)" };
                    string[] row10 = new string[] { "Maximum Demand - kW(I)" };
                    string[] row11 = new string[] { "Maximum Demand - kW(E)" };
                    string[] row12 = new string[] { "H1 Maximum Demand - kW(I)" };
                    string[] row13 = new string[] { "H1 Maximum Demand - kW(E)" };
                    string[] row14 = new string[] { "VOLTAGE(Vr)" };
                    string[] row15 = new string[] { "VOLTAGE(Vy)" };
                    string[] row16 = new string[] { "VOLTAGE(Vb)" };
                    string[] row17 = new string[] { "CURRENT(Ir)" };
                    string[] row18 = new string[] { "CURRENT(Iy)" };
                    string[] row19 = new string[] { "CURRENT(Ib)" };
                    string[] row20 = new string[] { "Power Factor" };
                    object[] rows = new object[] { row1, row2, row3, row4, row5, row6, row7, row8, row9, row10, row11, row12, row13,
                    row14, row15, row16, row17, row18, row19, row20};
                    //foreach (string[] rowArray in rows)
                    //{
                    //    dataGridView1.Rows.Add(rowArray);
                    //}
                    //dataGridView1.AutoResizeColumnHeadersHeight();
                    //dataGridView1.AutoResizeRows(DataGridViewAutoSizeRowsMode.AllCellsExceptHeaders);
                    DataTable dt11 = new DataTable();


                    dt11.Columns.Add("Parameter");

                    DataRow dt11row = dt11.NewRow();
                    foreach (string[] rowArray in rows)
                    {

                        dt11.Rows.Add(rowArray);
                    }
                    dataGridView3.DataSource = dt11;
                }
                else if (comboBox1.SelectedIndex == 1)
                {
                  
                    string[] row1 = new string[] { "LCD Check" };
                    string[] row2 = new string[] { "MeterSerialNo" };
                    string[] row3 = new string[] { "Real Time Clock (Date and Time)" };
                    string[] row4 = new string[] { "Phase Sequence check" };
                    string[] row5 = new string[] { "VOLTAGE(Vr)" };
                    string[] row6 = new string[] { "VOLTAGE(Vy)" };
                    string[] row7 = new string[] { "VOLTAGE(Vb)" };
                    string[] row8 = new string[] { "CURRENT(Ir)" };
                    string[] row9 = new string[] { "CURRENT(Iy)" };
                    string[] row10 = new string[] { "CURRENT(Ib)" };
                    string[] row11 = new string[] { "Neutral Current" };
                    string[] row12 = new string[] { "SIGNED PF(R-PHASE)" };
                    string[] row13 = new string[] { "SIGNED PF(Y-PHASE)" };
                    string[] row14 = new string[] { "SIGNED PF(B-PHASE)" };
                    string[] row15 = new string[] { "Power Factor" };
                    string[] row16 = new string[] { "Frequency" };
                    string[] row17 = new string[] { "R-Ph Active Power" };
                    string[] row18 = new string[] { "Y-Ph Active Power" };
                    string[] row19 = new string[] { "B-Ph Active Power" };
                    string[] row20 = new string[] { "Active Power" };
                    string[] row21 = new string[] { "Active Power(E)" };
                    string[] row22 = new string[] { "Apparent Power" };
                    string[] row23 = new string[] { "Apparent Power(E)" };
                    string[] row24 = new string[] { "Rising Demand - kW(I)" };
                    string[] row25 = new string[] { "Rising Demand - kW(E)" };
                    string[] row26 = new string[] { "Rising Demand Elapsed time" };
                    string[] row27 = new string[] { "Maximum Demand - kW(I)" };
                    string[] row28 = new string[] { "Maximum Demand - kW(E)" };
                    string[] row29 = new string[] { "H1 Maximum Demand - kW(I)" };
                    string[] row30 = new string[] { "H1 Maximum Demand - kW(E)" };
                    string[] row31 = new string[] { "H1 MD kW -Date & Time(I)" };
                    string[] row32 = new string[] { "H1 MD kW -Date & Time(E)" };
                    string[] row33 = new string[] { "Average Power Factor for Billing Period" };
                    string[] row34 = new string[] { "Average PF for Billing Period Export" };
                    string[] row35 = new string[] { "Cumulative Energy kWh(I)" };
                    string[] row36 = new string[] { "Cumulative Energy kWh-TZ1(I)" };
                    string[] row37 = new string[] { "Cumulative Energy kWh-TZ2(I)" };
                    string[] row38 = new string[] { "Cumulative Energy kWh-TZ3(I)" };
                    string[] row39 = new string[] { "Cumulative Energy kWh-TZ4(I)" };
                    string[] row40 = new string[] { "Cumulative Energy kWh-TZ5(I)" };
                    string[] row41 = new string[] { "Cumulative Energy kWh(E)" };
                    string[] row42 = new string[] { "Cumulative Energy kWh-TZ1(E)" };
                    string[] row43 = new string[] { "Cumulative Energy kWh-TZ2(E)" };
                    string[] row44 = new string[] { "Cumulative Energy kWh-TZ3(E)" };
                    string[] row45 = new string[] { "Cumulative Energy kWh-TZ4(E)" };
                    string[] row46 = new string[] { "Cumulative Energy kWh-TZ5(E)" };
                    string[] row47 = new string[] { "Cumulative Energy kVAh(I)" };
                    string[] row48 = new string[] { "Cumulative Energy kVAh(E)" };
                    string[] row49 = new string[] { "CUMM ENERGY KVARH Lag(I)" };
                    string[] row50 = new string[] { "CUMM ENERGY KVARH Lag(E)" };
                    string[] row51 = new string[] { "CUMM ENERGY KVARH LEAD(I)" };
                    string[] row52 = new string[] { "CUMM ENERGY KVARH LEAD(E)" };
                    string[] row53 = new string[] { "MD" };
                    string[] row54 = new string[] { "MD Reset Count" };
                    string[] row55 = new string[] { "H1 Total power on time" };
                    string[] row56 = new string[] { "Total power on time" };
                    string[] row57 = new string[] { "H1 Cumulative Energy kWh(I)" };
                    string[] row58 = new string[] { "H1 Cumulative Energy kWh-TZ1(I)" };
                    string[] row59 = new string[] { "H1 Cumulative Energy kWh-TZ2(I)" };
                    string[] row60 = new string[] { "H1 Cumulative Energy kWh-TZ3(I)" };
                    string[] row61 = new string[] { "H1 Cumulative Energy kWh-TZ4(I)" };
                    string[] row62 = new string[] { "H1 Cumulative Energy kWh-TZ5(I)" };
                    string[] row63 = new string[] { "H1 Cumulative Energy kWh(E)" };
                    string[] row64 = new string[] { "H1 Cumulative Energy kWh-TZ1(E)" };
                    string[] row65 = new string[] { "H1 Cumulative Energy kWh-TZ2(E)" };
                    string[] row66 = new string[] { "H1 Cumulative Energy kWh-TZ3(E)" };
                    string[] row67 = new string[] { "H1 Cumulative Energy kWh-TZ4(E)" };
                    string[] row68 = new string[] { "H1 Cumulative Energy kWh-TZ5(E)" };
                    string[] row69 = new string[] { "H1 Cumulative Energy kVAh(I)" };
                    string[] row70 = new string[] { "H1 Cumulative Energy kVAh(E)" };
                    string[] row71 = new string[] { "H1 Average Power Factor for Billing Period" };
                    string[] row72 = new string[] { "H1 BP Average power factor(E)" };
                    string[] row73 = new string[] { "H2 Cumulative Energy kWh(I)" };
                    string[] row74 = new string[] { "H2 Cumulative Energy kWh(E)" };
                    string[] row75 = new string[] { "H2 Cumulative Energy kVAh(I)" };
                    string[] row76 = new string[] { "H2 Cumulative Energy kVAh(E)" };
                    string[] row77 = new string[] { "H2 Average Power Factor for Billing Period" };
                    string[] row78 = new string[] { "H2 BP Average power factor(E)" };
                    string[] row79 = new string[] { "H2 Maximum Demand - kW(I)" };
                    string[] row80 = new string[] { "H2 Maximum Demand - kW(E)" };
                    string[] row81 = new string[] { "H2 Total power on time" };
                    string[] row82 = new string[] { "Tamper Data" };
                    string[] row83 = new string[] { "Magnetic Indication" };
                    string[] row84 = new string[] { "MD Reset date" };
                    string[] row85 = new string[] { "MD Reset Time" };
                    object[] rows = new object[] { row1, row2, row3, row4, row5, row6, row7, row8, row9, row10, row11, row12, row13,
                    row14, row15, row16, row17, row18, row19, row20, row21, row22, row23, row24, row25, row26,
                    row27, row28, row29, row30, row31, row32, row33, row34, row35, row36, row37, row38, row39,
                    row39, row40, row41, row42, row43, row44, row45, row46, row47, row48, row49, row50, row51 ,row52,row53,row54,row55,
                      row56, row57, row58, row59, row60, row61, row62, row63, row64, row65, row66, row67, row68 ,row69,row70,row71,row72,
                      row73, row74, row75, row76, row77, row78, row79, row80, row81, row82, row83, row84, row84 ,row85};
                   
                    DataTable dt11 = new DataTable();


                    dt11.Columns.Add("Parameter");

                    DataRow dt11row = dt11.NewRow();
                    foreach (string[] rowArray in rows)
                    {

                        dt11.Rows.Add(rowArray);
                    }
                    dataGridView3.DataSource = dt11;
                   
                }
            }
        }
        
        private void button1_Click(object sender, EventArgs e)
        {

            if (dataGridView3.Rows.Count>1)
            {
            DataTable dt11 = new DataTable();

            dt11.Columns.Add("Parameter");

            DataRow dt11row = dt11.NewRow();
        
                for (int i = 0; i < dataGridView3.Rows.Count; i++)
            {

                dt11.Rows.Add(dataGridView3.Rows[i].Cells[1].Value.ToString());
            }
            dataGridView2.DataSource = dt11;
            }

        }
        
        private void button2_Click(object sender, EventArgs e)
        {
            dataGridView2.DataSource = null;
            dataGridView2.Rows.Clear();
            dataGridView2.Columns.Clear();
            dataGridView2.Refresh();
            //for (int test1 = 0; test1 < dataGridView2.RowCount; test1++)
            //{
            //    dataGridView2.Rows.RemoveAt(test1);
            //    test1--;
            //}
        }
        string datatype11;
        Int32 datalnth;
        public void DataType(string ChkDataType)
        {
            if (ChkDataType == "H1 Average PF")
            { datatype11 = "00"; }
            if (ChkDataType == "Cumulative Net kWh")
            { datatype11 = "01"; }
            if (ChkDataType == "Average PF(I)")
            { datatype11 = "02"; }
            if (ChkDataType == "Average PF(E)")
            { datatype11 = "03"; }
            if (ChkDataType == "LCD Check")
            { datatype11 = "04"; }
            if (ChkDataType == "MeterSerialNo")
            { datatype11 = "05"; }
            if (ChkDataType == "Real Time Clock (Date and Time)")
            { datatype11 = "06"; }
            if (ChkDataType == "Phase Sequence check")
            { datatype11 = "07"; }
            if (ChkDataType == "VOLTAGE(Vr)")
            { datatype11 = "08"; }
            if (ChkDataType == "VOLTAGE(Vy)")
            { datatype11 = "09"; }
            if (ChkDataType == "VOLTAGE(Vb)")
            { datatype11 = "0A"; }
            if (ChkDataType == "CURRENT(Ir)")
            { datatype11 = "0B"; }
            if (ChkDataType == "CURRENT(Iy)")
            { datatype11 = "0C"; }
            if (ChkDataType == "CURRENT(Ib)")
            { datatype11 = "0D"; }
            if (ChkDataType == "Neutral Current")
            { datatype11 = "0E"; }
            if (ChkDataType == "SIGNED PF(R-PHASE)")
            { datatype11 = "0F"; }
            if (ChkDataType == "SIGNED PF(Y-PHASE)")
            { datatype11 = "10"; }
            if (ChkDataType == "SIGNED PF(B-PHASE)")
            { datatype11 = "11"; }
            if (ChkDataType == "Power Factor")
            { datatype11 = "12"; }
            if (ChkDataType == "Frequency")
            { datatype11 = "13"; }
            if (ChkDataType == "R-Ph Active Power")
            { datatype11 = "14"; }
            if (ChkDataType == "Y-Ph Active Power")
            { datatype11 = "15"; }
            if (ChkDataType == "B-Ph Active Power")
            { datatype11 = "16"; }
            if (ChkDataType == "Active Power")
            { datatype11 = "17"; }
            if (ChkDataType == "Active Power(E)")
            { datatype11 = "18"; }
            if (ChkDataType == "Apparent Power")
            { datatype11 = "19"; }
            if (ChkDataType == "Apparent Power(E)")
            { datatype11 = "1A"; }
            if (ChkDataType == "Rising Demand - kW(I)")
            { datatype11 = "1B"; }
            if (ChkDataType == "Rising Demand - kW(E)")
            { datatype11 = "1C"; }
            if (ChkDataType == "Rising Demand Elapsed time")
            { datatype11 = "1D"; }
            if (ChkDataType == "Maximum Demand - kW(I)")
            { datatype11 = "1E"; }
            if (ChkDataType == "Maximum Demand - kW(E)")
            { datatype11 = "1F"; }
            if (ChkDataType == "H1 Maximum Demand - kW(I)")
            { datatype11 = "20"; }
            if (ChkDataType == "H1 Maximum Demand - kW(E)")
            { datatype11 = "21"; }
            if (ChkDataType == "H1 MD kW -Date & Time(I)")
            { datatype11 = "22"; }
            if (ChkDataType == "H1 MD kW -Date & Time(E)")
            { datatype11 = "23"; }
            if (ChkDataType == "Average Power Factor for Billing Period")
            { datatype11 = "24"; }
            if (ChkDataType == "Average PF for Billing Period Export")
            { datatype11 = "25"; }
            if (ChkDataType == "Cumulative Energy kWh(I)")
            { datatype11 = "26"; }
            if (ChkDataType == "Cumulative Energy kWh-TZ1(I)")
            { datatype11 = "27"; }
            if (ChkDataType == "Cumulative Energy kWh-TZ2(I)")
            { datatype11 = "28"; }
            if (ChkDataType == "Cumulative Energy kWh-TZ3(I)")
            { datatype11 = "29"; }
            if (ChkDataType == "Cumulative Energy kWh-TZ4(I)")
            { datatype11 = "2A"; }
            if (ChkDataType == "Cumulative Energy kWh-TZ5(I)")
            { datatype11 = "2B"; }
            if (ChkDataType == "Cumulative Energy kWh(E)")
            { datatype11 = "2C"; }
            if (ChkDataType == "Cumulative Energy kWh-TZ1(E)")
            { datatype11 = "2D"; }
            if (ChkDataType == "Cumulative Energy kWh-TZ2(E)")
            { datatype11 = "2E"; }
            if (ChkDataType == "Cumulative Energy kWh-TZ3(E)")
            { datatype11 = "2F"; }
            if (ChkDataType == "Cumulative Energy kWh-TZ4(E)")
            { datatype11 = "30"; }
            if (ChkDataType == "Cumulative Energy kWh-TZ5(E)")
            { datatype11 = "31"; }
            if (ChkDataType == "Cumulative Energy kVAh(I)")
            { datatype11 = "32"; }
            if (ChkDataType == "Cumulative Energy kVAh(E)")
            { datatype11 = "33"; }
            if (ChkDataType == "CUMM ENERGY KVARH Lag(I)")
            { datatype11 = "34"; }
            if (ChkDataType == "CUMM ENERGY KVARH Lag(E)")
            { datatype11 = "35"; }
            if (ChkDataType == "CUMM ENERGY KVARH LEAD(I)")
            { datatype11 = "36"; }
            if (ChkDataType == "CUMM ENERGY KVARH LEAD(E)")
            { datatype11 = "37"; }
            if (ChkDataType == "MD")
            { datatype11 = "38"; }
            if (ChkDataType == "MD Reset Count")
            { datatype11 = "39"; }
            if (ChkDataType == "H1 Total power on time")
            { datatype11 = "3A"; }
            if (ChkDataType == "Total power on time")
            { datatype11 = "3B"; }
            if (ChkDataType == "H1 Cumulative Energy kWh(I)")
            { datatype11 = "3C"; }
            if (ChkDataType == "H1 Cumulative Energy kWh-TZ1(I)")
            { datatype11 = "3D"; }
            if (ChkDataType == "H1 Cumulative Energy kWh-TZ2(I)")
            { datatype11 = "3E"; }
            if (ChkDataType == "H1 Cumulative Energy kWh-TZ3(I)")
            { datatype11 = "3F"; }
            if (ChkDataType == "H1 Cumulative Energy kWh-TZ4(I)")
            { datatype11 = "40"; }
            if (ChkDataType == "H1 Cumulative Energy kWh-TZ5(I)")
            { datatype11 = "41"; }
            if (ChkDataType == "H1 Cumulative Energy kWh(E)")
            { datatype11 = "42"; }
            if (ChkDataType == "H1 Cumulative Energy kWh-TZ1(E)")
            { datatype11 = "43"; }
            if (ChkDataType == "H1 Cumulative Energy kWh-TZ2(E)")
            { datatype11 = "44"; }
            if (ChkDataType == "H1 Cumulative Energy kWh-TZ3(E)")
            { datatype11 = "45"; }
            if (ChkDataType == "H1 Cumulative Energy kWh-TZ4(E)")
            { datatype11 = "46"; }
            if (ChkDataType == "H1 Cumulative Energy kWh-TZ5(E)")
            { datatype11 = "47"; }
            if (ChkDataType == "H1 Cumulative Energy kVAh(I)")
            { datatype11 = "48"; }
            if (ChkDataType == "H1 Cumulative Energy kVAh(E)")
            { datatype11 = "49"; }
            if (ChkDataType == "H1 Average Power Factor for Billing Period")
            { datatype11 = "4A"; }
            if (ChkDataType == "H1 BP Average power factor(E)")
            { datatype11 = "4B"; }
            if (ChkDataType == "H2 Cumulative Energy kWh(I)")
            { datatype11 = "4C"; }
            if (ChkDataType == "H2 Cumulative Energy kWh(E)")
            { datatype11 = "4D"; }
            if (ChkDataType == "H2 Cumulative Energy kVAh(I)")
            { datatype11 = "4E"; }
            if (ChkDataType == "H2 Cumulative Energy kVAh(E)")
            { datatype11 = "4F"; }
            if (ChkDataType == "H2 Average Power Factor for Billing Period")
            { datatype11 = "50"; }
            if (ChkDataType == "H2 BP Average power factor(E)")
            { datatype11 = "51"; }
            if (ChkDataType == "H2 Maximum Demand - kW(I)")
            { datatype11 = "52"; }
            if (ChkDataType == "H2 Maximum Demand - kW(E)")
            { datatype11 = "53"; }
            if (ChkDataType == "H2 Total power on time")
            { datatype11 = "54"; }
            if (ChkDataType == "Tamper Data")
            { datatype11 = "55"; }
            if (ChkDataType == "Magnetic Indication")
            { datatype11 = "56"; }
            if (ChkDataType == "MD Reset date")
            { datatype11 = "57"; }
            if (ChkDataType == "MD Reset Time")
            { datatype11 = "58"; }
        }
        public byte Crc8(byte inCrc, byte inData)
        {
            int i, p;
            byte val;


            p = inCrc ^ inData;
            val = (byte)p;
            for (i = 0; i < 8; i++)
            {
                if ((val & 0x80) != 0)
                {
                    val <<= 1;
                    val ^= 0x07;
                }
                else
                {
                    val <<= 1;
                }
            }
            return val;
        }
        byte checksum = 0; bool stop;
        string[] MasterArray = new string[0];
        bool realdata;
        private void button3_Click(object sender, EventArgs e)
        {
            if (comboBox2.Text != "Select Serial Port" && comboBox3.Text != "Baud Rate")
            {
                if (dataGridView2.Rows.Count >= 1)
                {
                    string[] parameterlist = new string[dataGridView2.Rows.Count];
                    string[] parametelength = new string[dataGridView2.Rows.Count];
                    for (int i = 0; i < dataGridView2.Rows.Count; i++)
                    {
                        DataType(Convert.ToString(dataGridView2.Rows[i].Cells[0].Value));
                        parameterlist[i] = datatype11;
                     
                    }
                    int payload = 0;
                    string[] rcvArray = new string[0];
                    string chckdata = "";
                    byte checksum = 0;
                    string ch;
                    //string[] rcvArray = new string[0];
                    byte[] byteArray = new byte[0];
                    byte[] cmd = new byte[0];
                    if (radioButton1.Checked == true)
                    {
                      
                      if(comboBox1.SelectedIndex==0)
                      {
                        cmd = new byte[] { 0x41, 0x45, 0x57, 0xFF, 0xFF, 0xFF, 0xFF, 0x18, 0x01, 0xCC, };
                      }
                      else if (comboBox1.SelectedIndex == 1)
                      {
                          cmd = new byte[] { 0x41, 0x45, 0x57, 0xFF, 0xFF, 0xFF, 0xFF, 0x18, 0x02, 0xCC, };
                        }
                        Int32 len = (parameterlist.Length) * 2;
                        string hrl = (len).ToString("X");
                        byte hrrl = (byte)(int.Parse(hrl, NumberStyles.HexNumber));
                        Array.Resize(ref cmd, cmd.Length + 1);
                        cmd[cmd.Length - 1] = hrrl;
                        for (int i = 0; i < parameterlist.Length; i++)
                        {
                            string hr1 = int.Parse(parameterlist[i]).ToString("X");
                            byte hrr = (byte)(int.Parse(hr1, NumberStyles.HexNumber));
                            Array.Resize(ref cmd, cmd.Length + 1);
                            cmd[cmd.Length - 1] = hrr;
                            byte a3 = 12;
                            Array.Resize(ref cmd, cmd.Length + 1);
                            cmd[cmd.Length - 1] = a3;
                        }


                        for (int i = 0; i < cmd.Length; i++)
                        {
                            byte chksumdata = (byte)(cmd[i]);
                            checksum = Crc8(checksum, chksumdata);
                            ch = checksum.ToString("X");
                        }
                        Array.Resize(ref cmd, cmd.Length + 1);
                        cmd[cmd.Length - 1] = (byte)checksum;
                      
                    }
                    else if (radioButton2.Checked == true)
                    {
                        if (comboBox1.SelectedIndex == 0)
                        {
                            cmd = new byte[] { 0x41, 0x45, 0x57, 0xFF, 0xFF, 0xFF, 0xFF, 0x19, 0x01, 0xCC, };
                        }
                        else if (comboBox1.SelectedIndex == 1)
                        {
                            cmd = new byte[] { 0x41, 0x45, 0x57, 0xFF, 0xFF, 0xFF, 0xFF, 0x19, 0x02, 0xCC, };
                        }
                        Int32 len = (parameterlist.Length) * 2;
                        string hrl = (len).ToString("X");
                        byte hrrl = (byte)(int.Parse(hrl, NumberStyles.HexNumber));
                        Array.Resize(ref cmd, cmd.Length + 1);
                        cmd[cmd.Length - 1] = hrrl;
                        for (int i = 0; i < parameterlist.Length; i++)
                        {
                            string hr1 = int.Parse(parameterlist[i]).ToString("X");
                            byte hrr = (byte)(int.Parse(hr1, NumberStyles.HexNumber));
                            Array.Resize(ref cmd, cmd.Length + 1);
                            cmd[cmd.Length - 1] = hrr;
                            byte a3 = 60;
                            Array.Resize(ref cmd, cmd.Length + 1);
                            cmd[cmd.Length - 1] = a3;
                        }
                        for (int i = 0; i < cmd.Length; i++)
                        {
                          
                            byte chksumdata = (byte)(cmd[i]);
                            checksum = Crc8(checksum, chksumdata);
                            ch = checksum.ToString("X");
                        }
                        Array.Resize(ref cmd, cmd.Length + 1);
                        cmd[cmd.Length - 1] = (byte)checksum;
                    }
                    if (cmd.Length > 1)
                    {
                        if (!serialPort1.IsOpen)
                            serialPort1.Open();
                        serialPort1.BaseStream.Flush();
                        serialPort1.DiscardInBuffer();
                        serialPort1.DiscardOutBuffer();
                        serialPort1.Write(cmd, 0, cmd.Length);
                        while (true)
                        {
                            try
                            {
                                serialPort1.ReadTimeout = 10000;
                                int portdata = serialPort1.ReadByte();
                                string data = int.Parse(portdata.ToString()).ToString("X");
                                if (data.Length == 1)
                                    data = "0" + data;
                                chckdata = chckdata + data;
                                if (realdata && rcvArray.Length == 3 && data == "FF")
                                {
                                    rcvArray = new string[0];
                                    chckdata = "";
                                    realdata = false;
                                }
                                if (rcvArray.Length == 3 && data != "FF")
                                {
                                    realdata = true;
                                }
                                if (realdata)
                                {
                                    Array.Resize(ref rcvArray, rcvArray.Length + 1);
                                    rcvArray[rcvArray.Length - 1] = data;
                                }
                                else if (chckdata.Length >= 6 && chckdata.Substring(chckdata.Length - 6, 6) == "414557")
                              
                                {

                                    realdata = true;
                                    Array.Resize(ref rcvArray, rcvArray.Length + 3);

                                    rcvArray[rcvArray.Length - 3] = "41";
                                    rcvArray[rcvArray.Length - 2] = "45";
                                    rcvArray[rcvArray.Length - 1] = "57";

                                }
                                if (rcvArray.Length == 14)
                                {
                                    payload = Convert.ToInt32((rcvArray[10]), 16);
                                    if (rcvArray[0] + rcvArray[1] + rcvArray[2] != "414557")
                                    {

                                        MessageBox.Show("TRY AGAIN!");

                                    }
                                    if (rcvArray[11] + rcvArray[12] + rcvArray[13] == "534554")
                                    {

                                        MessageBox.Show(" SET SUCESSFULLY............. ");
                                        stop = true;

                                        break;
                                    }
                                }

                            }


                            catch (Exception o)
                            {

                                MessageBox.Show("TRY AGAIN!");
                                break;
                            }

                        }
                    }
                    else
                    {
                        MessageBox.Show("PLz Select Mode....");
                    }
                }
                serialPort1.Close();
            }
            else
            {
                MessageBox.Show("Select Serial Port and Baud Rate!!!!!");
            }
        }
        DataGridViewCheckBoxCell ch1 = new DataGridViewCheckBoxCell();
        DataTable dt1 = new DataTable();
        bool enter = true;
        private void dataGridView1_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            //OleDbConnection cn = new OleDbConnection(ConnectionString);

            //cn.Open();
            string[] masterarr = new string[0];

            ch1 = (DataGridViewCheckBoxCell)dataGridView1.Rows[dataGridView1.CurrentRow.Index].Cells[0];
            if (ch1.Value == null)
                ch1.Value = false;
            switch (ch1.Value.ToString())
            {
                case "True":
                    ch1.Value = false;

                    if (e.ColumnIndex == 0 && e.RowIndex != -1)
                    {
                        int producrID = Convert.ToInt32(dataGridView1.Rows[e.RowIndex].Cells["Select"].Value);
                    }
                    // ind = e.RowIndex;
                    string unselect = dataGridView1.Rows[e.RowIndex].Cells[1].Value.ToString();
                    dataGridView2.SelectionMode = DataGridViewSelectionMode.FullRowSelect;


                    if (e.ColumnIndex == 0)
                    {
                        for (int i = 0; i < dataGridView2.Rows.Count; i++)
                        {
                            if (dataGridView2.Rows[i].Cells[0].Value.ToString() == unselect)
                            {

                                dataGridView2.Rows.Remove(dataGridView2.Rows[i]);
                                i--;
                            }

                        }
                    }
                    break;
                case "False":
                    ch1.Value = true;
                    if (e.ColumnIndex == 0 && e.RowIndex != -1)
                    {
                        int producrID = Convert.ToInt32(dataGridView1.Rows[e.RowIndex].Cells["Select"].Value);
                    }


                    if (dataGridView2.Rows.Count != 0)
                    {
                        for (int r = 0; r < dataGridView2.Rows.Count; r++)//****************************
                        {
                            if (dataGridView1.Rows[e.RowIndex].Cells[1].Value.ToString() == dataGridView2.Rows[r].Cells[0].Value.ToString())//******************
                            {
                                MessageBox.Show(" Already in List ");
                                enter = false;
                                break;
                            }
                            else
                            {


                            }
                        }
                    }
                    else
                    {


                       // OleDbDataAdapter da = new OleDbDataAdapter("select [Sequence] from TodPara where Sequence = '" + dataGridView1.Rows[e.RowIndex].Cells[1].Value.ToString() + "'", cn);
                       
                       // da.Fill(dt1);
                        enter = false;
                    }
                    if (dataGridView2.Rows.Count != 0 && enter == true)
                    {
                        int indd = 1;
                      //  OleDbDataAdapter da = new OleDbDataAdapter("select [Sequence] from TodPara where Sequence = '" + dataGridView1.Rows[e.RowIndex].Cells[1].Value.ToString() + "'", cn);
                       // da.Fill(dt1);
                    }

                  //  foreach (string[] rowArray in rows)
                   // {
                    dataGridView2.Rows.Add(dataGridView1.Rows[e.RowIndex].Cells[1].Value.ToString());
                   // }

                  //  dataGridView2.DataSource = dt1;
                  //  cn.Close();
                    enter = true;



                    break;
            }
        }

        private void dataGridView1_CellClick(object sender, DataGridViewCellEventArgs e)
        {
           
        }

        private void dataGridView3_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {

            string[] masterarr = new string[0];

            ch1 = (DataGridViewCheckBoxCell)dataGridView3.Rows[dataGridView3.CurrentRow.Index].Cells[0];
            if (ch1.Value == null)
                ch1.Value = false;
            switch (ch1.Value.ToString())
            {
                case "True":
                    ch1.Value = false;

                    if (e.ColumnIndex == 0 && e.RowIndex != -1)
                    {
                        int producrID = Convert.ToInt32(dataGridView3.Rows[e.RowIndex].Cells["Select"].Value);
                    }

                    string unselect = dataGridView3.Rows[e.RowIndex].Cells[1].Value.ToString();
                    dataGridView3.SelectionMode = DataGridViewSelectionMode.FullRowSelect;


                    if (e.ColumnIndex == 0)
                    {
                        for (int i = 0; i < dataGridView2.Rows.Count; i++)
                        {
                            if (dataGridView2.Rows[i].Cells[0].Value.ToString() == unselect)
                            {

                                dataGridView2.Rows.Remove(dataGridView2.Rows[i]);
                                i--;
                            }

                        }
                    }
                    break;
                case "False":
                    ch1.Value = true;
                    if (e.ColumnIndex == 0 && e.RowIndex != -1)
                    {
                        int producrID = Convert.ToInt32(dataGridView3.Rows[e.RowIndex].Cells["Select"].Value);
                    }


                    if (dataGridView2.Rows.Count != 0)
                    {
                        for (int r = 0; r < dataGridView2.Rows.Count; r++)//****************************
                        {
                            if (dataGridView3.Rows[e.RowIndex].Cells[1].Value.ToString() == dataGridView2.Rows[r].Cells[0].Value.ToString())//******************
                            {
                                MessageBox.Show(" Already in List ");
                                enter = false;
                                break;
                            }
                            else
                            {


                            }
                        }
                    }
                    else
                    {

                        enter = false;
                    }
                    if (dataGridView2.Rows.Count != 0 && enter == true)
                    {
                        int indd = 1;
                      
                    }

                    dataGridView2.Rows.Add(dataGridView3.Rows[e.RowIndex].Cells[1].Value.ToString());
               
                    enter = true;

                    break;
            }
        }
    }
}

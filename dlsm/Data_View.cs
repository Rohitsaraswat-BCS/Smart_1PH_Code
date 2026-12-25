using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;

namespace dlsm
{
   // string[] hh = new string[0];
    public partial class Data_View : Form
    {
        // string[] hh = new string[0];
        public Data_View(string [] hh,int rr)
        {
            int len = hh.Length;
            fndata = new string[len];
            Array.Copy(hh, fndata, hh.Length);
            hh = new string[0];
            row = rr;
            InitializeComponent();
        }
        string[] fndata = new string[0];
        int row;
       // string[] hh = new string[0];
        private void Data_View_Load(object sender, EventArgs e)
        {
           
            dataGridView1.Columns.Clear();
            dataGridView1.Rows.Clear();
             dataGridView1.ColumnCount = row;
            int roe=0;
            int chh = 0;
           // while (roe < row)
           // {
            string[] columnArray = new string[] { "TOD1Time", "TOD2Time", "TOD3Time", "TOD4Time", "TOD5Time", "TOD6Time", "TOD7Time", "TOD8Time" };
          if(fndata.Length!=0)
          {
            if (fndata[0].Contains("TOD"))
            {
                for (int i = 0; i < row; i++)
                {
                   // string[] dt = fndata[i].Split('_');
                    dataGridView1.Columns[i].Name = columnArray[i].ToString();

                }
                dataGridView1.Rows.Add();
                for (int i = 0; i < fndata.Length; i++)
                {
                    string[] dt = fndata[i].Split('_');
                    dataGridView1.Rows[roe].Cells[chh].Value = dt[1].ToString();
                    chh++;
                    string hh = "TOD" + "1" + " " + "time";
                    int h = i + 1;
                    if (fndata.Length > h)
                    {
                        if (fndata[h].Contains(hh))
                        {
                            dataGridView1.Rows.Add();
                            chh = 0;
                            roe++;
                        }
                    }
                }

            }
            else
            {
                for (int i = 0; i < row; i++)
                {
                    string[] dt = fndata[i].Split('_');
                    dataGridView1.Columns[i].Name = dt[0].ToString();

                }
                dataGridView1.Rows.Add();
                for (int i = 0; i < fndata.Length; i++)
                {
                    string[] dt = fndata[i].Split('_');
                    dataGridView1.Rows[roe].Cells[chh].Value = dt[1].ToString();
                    chh++;
                    string hh = "TOD" + "1" + " " + "time";
                    if (chh == row)
                    {
                        dataGridView1.Rows.Add();
                        chh = 0;
                        roe++;
                    }
                }
            }
        }
                fndata = new string[0];
               // roe++;
          //  }
        }
    }
}

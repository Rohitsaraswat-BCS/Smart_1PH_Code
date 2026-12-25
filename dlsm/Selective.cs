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
    public partial class Selective : Form
    {
        public Selective()
        {
         
            InitializeComponent();
        }
        public DateTime  date1 { get; set; }
        public DateTime date2 { get; set; }
        public string entry { get; set; }
        public string datatype { get; set; }
        public string entrytype { get; set; }

        private void comboBox2_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (comboBox2.SelectedIndex == 0)
            {
                textBox1.Enabled = true;
                dateTimePicker1.Enabled = false;
                dateTimePicker2.Enabled = false;
                button1.Enabled = true;
            }
            else if (comboBox2.SelectedIndex == 1)
            {
                textBox1.Enabled = false;
                dateTimePicker1.Enabled = true;
                dateTimePicker2.Enabled = true;
                button1.Enabled = true;
            }
        }

        private void button1_Click(object sender, EventArgs e)
        {
            if(comboBox1.SelectedIndex!=-1&&comboBox2.SelectedIndex!=-1)
            {
                datatype = comboBox1.SelectedItem.ToString();
                entrytype = comboBox2.SelectedItem.ToString();
                entry = textBox1.Text;
               
                date1 = dateTimePicker1.Value;
                date2 = dateTimePicker2.Value;
                this.Hide();
            }
        }

        private void Selective_Load(object sender, EventArgs e)
        {
           
        }

        private void comboBox1_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (comboBox1.SelectedIndex == 1)
            {
                dateTimePicker1.CustomFormat = "MMMMdd, yyyy  |  HH:mm";
                dateTimePicker2.CustomFormat = "MMMMdd, yyyy  |  HH:mm";
                comboBox2.Items.Clear();
                comboBox2.Items.Add("Entry");
                comboBox2.Items.Add("DateTime");
            }
            else
            {
                dateTimePicker1.CustomFormat = "MMMMdd, yyyy  |  HH:mm";
                dateTimePicker2.CustomFormat = "MMMMdd, yyyy  |  HH:mm";
                comboBox2.Items.Clear();
                comboBox2.Items.Add("Entry");
                comboBox2.Items.Add("DateTime");
            }
        }
    }
}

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
    public class Product
    {
        public Product() { }
        public int ProductID { get; set; }
        public string text { get; set; }
        public double Price { get; set; }
    }
    public partial class Com : Form
    {
        public Com()
        {
            InitializeComponent();
        }
       
        private void comboBox1_SelectedIndexChanged(object sender, EventArgs e)
        {

        }

        private void comboBox2_SelectedIndexChanged(object sender, EventArgs e)
        {

        }

        private void comboBox3_SelectedIndexChanged(object sender, EventArgs e)
        {

        }

        private void comboBox8_SelectedIndexChanged(object sender, EventArgs e)
        {
           
        }

        private void button1_Click(object sender, EventArgs e)
        {
            //Form1 _form1 = new Form1();
            
           // this._form _form1.textBox1.Text;
        }
    }
}

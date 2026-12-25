using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using System.IO;
using System.IO.Ports;
using System.Data.OleDb;

namespace dlsm
{
    public partial class Form1 : Form
    {
        public Form1()
        {
            InitializeComponent();
        }
        OleDbConnection c1;
        OleDbCommand cmd;
        OleDbDataReader dr;

        private void Form1_Load(object sender, EventArgs e)
        {

        }
        string data = "";
        string g;
        string qa;
        string ti;
        string h;
        string n;
        string it;
        string tti;
        string nm;
        string iti;
        string nii;
        string ttti;
        string nnm;
        string iii;
        string nnii;
        string nn;
        string xxx;
        string bb;
        string df;
        string foldername1 = "License_key";
       // string abz = (@"C:\AEWBCSLicense\\License_key\\");
        string abz = (@"C:\AEWBCS\\Ordain_V1.1.10\\License\\License_key\\");
       // @"C:\AEWBCS\License\" + "\\Generation_key\\" + "GENKEY" + ".lbk";
      //  C:\AEWBCS\License

        private void button1_Click(object sender, EventArgs e)
        {
            OpenFileDialog openFile = new OpenFileDialog();
            openFile.DefaultExt = "text";
            openFile.Filter = "txt files (*.lbk)|*.lbk";
            openFile.InitialDirectory = Application.StartupPath;
            openFile.ShowDialog();
            string FileName = openFile.FileName;
            if(FileName!="")
            {
            string[] lines = File.ReadAllLines("" + FileName + "");
            string[] split = new string[0];


            split = lines[0].Split('@', '\r');
            
         //   string t1 = lines[0].Substring(0,4);
         //   string t2 = lines[0].Substring(4, 4);
         //   string t3 = lines[0].Substring(8, 4);
         //   string t4 = lines[0].Substring(12, 4);

         //   string a = (lines[0].Substring(0, 1));
         //   byte[] bytes = Encoding.ASCII.GetBytes(a);
         //   string abc = bytes[0].ToString();
         //   int xyz = int.Parse(abc);
         //   if (xyz >= 97 && xyz <= 115)
         //   {
         //       xyz = xyz + 7;
         //       char ba = (char)xyz;
         //       g = ba.ToString();
         //   }
         //   if (xyz >= 116 && xyz <= 122)
         //   {
         //       xyz = xyz - 7;
         //       char ba = (char)xyz;
         //       g = ba.ToString();
         //   }
         //   if (xyz >= 65 && xyz <= 83)
         //   {
         //       xyz = xyz + 7;
         //       char ba = (char)xyz;
         //       g = ba.ToString();
         //   }
         //  else if (xyz >= 84 && xyz <= 90)
         //   {
         //       xyz = xyz - 7;
         //       char ba = (char)xyz;
         //       g = ba.ToString();
         //   }
         //   else if (xyz >= 48 && xyz <= 52)
         //   {
         //       xyz = xyz + 2;
         //       char ba = (char)xyz;
         //       g = ba.ToString();
         //   }
         //   else if (xyz >= 53 && xyz <= 57)
         //   {
         //       xyz = xyz - 2;
         //       char ba = (char)xyz;
         //       g = ba.ToString();
         //   }
         //   //string b = (lines[0].Substring(1, 1));
         //   int chain = 0;

         //   //  Random at = new Random();
         //   chain = at.Next(2, 60);

         //  string b = imange.Substring(chain, 1);
         //  // b = "D";
         //   string c = (lines[0].Substring(2, 1));
         //   byte[] byt = Encoding.ASCII.GetBytes(c);
         //   string qw = byt[0].ToString();
         //   int rr = int.Parse(qw);
         //   if (rr >= 97 && rr <= 115)
         //   {
         //       rr = rr + 7;
         //       char ba = (char)rr;
         //       qa = ba.ToString();
         //   }
         //   if (rr >= 116 && rr <= 122)
         //   {
         //       rr = rr - 7;
         //       char ba = (char)rr;
         //       qa = ba.ToString();
         //   }
         //   if (rr >= 65 && rr <= 83)
         //   {
         //       rr = rr + 7;
         //       char ba = (char)rr;
         //       qa = ba.ToString();
         //   }
         //   else if (rr >= 84 && rr <= 90)
         //   {
         //       rr = rr - 7;
         //       char ba = (char)rr;
         //       qa = ba.ToString();
         //   }
         //   else if (rr >= 48 && rr <= 52)
         //   {
         //       rr = rr + 2;
         //       char ba = (char)rr;
         //       qa = ba.ToString();
         //   }
         //   else if (rr >= 53 && rr <= 57)
         //   {
         //       rr = rr - 2;
         //       char ba = (char)rr;
         //       qa = ba.ToString();
         //   }
         //  // string d = (lines[0].Substring(3, 1));
         //   int china = 0;

         //   //  Random atb = new Random();
         //   china = at.Next(2, 60);

         // string d = imange.Substring(china, 1);
           
          
         ////   d = "S";
         //   string v = g + b + qa + d;
    
         //   string t = (lines[0].Substring(4, 1));
         //   byte[] byts = Encoding.ASCII.GetBytes(t);
         //   string tr = byts[0].ToString();
         //   int tg = int.Parse(tr);
         //   if (tg >= 97 && tg <= 115)
         //   {
         //       tg = tg + 7;
         //       char ba = (char)tg;
         //       ti = ba.ToString();
         //   }
         //   if (tg >= 116 && tg <= 122)
         //   {
         //       tg = tg - 7;
         //       char ba = (char)tg;
         //       ti = ba.ToString();
         //   }
         //   if (tg >= 65 && tg <= 83)
         //   {
         //       tg = tg + 7;
         //       char ba = (char)tg;
         //       ti = ba.ToString();
         //   }
         //   else if (tg >= 84 && tg <= 90)
         //   {
         //       tg = tg - 7;
         //       char ba = (char)tg;
         //       ti = ba.ToString();
         //   }
         //   else if (tg >= 48 && tg <= 52)
         //   {
         //       tg = tg + 2;
         //       char ba = (char)xyz;
         //       ti = ba.ToString();
         //   }
         //   else if (tg >= 53 && tg <= 57)
         //   {
         //       tg = tg - 2;
         //       char ba = (char)xyz;
         //       ti = ba.ToString();
         //   }
         //   //string f = (lines[0].Substring(5, 1));
         //  // nn = "L";
         //   int chin = 0;


         //   chin = at.Next(2, 60);

         //   nn = imange.Substring(chin, 1);

         //   string dj = (lines[0].Substring(6, 1));
         //   byte[] bits = Encoding.ASCII.GetBytes(dj);
         //   string rt = bits[0].ToString();
         //   int gt = int.Parse(rt);

         //   if (gt >= 97 && gt <= 115)
         //   {
         //       gt = gt + 7;
         //       char ba = (char)gt;
         //       it = ba.ToString();
         //   }
         //   if (gt >= 116 && gt <= 122)
         //   {
         //       gt = gt - 7;
         //       char ba = (char)gt;
         //       it = ba.ToString();
         //   }
            
         //   if (gt >= 65 && gt <= 83)
         //   {
         //       gt = gt + 7;
         //       char ba = (char)gt;
         //       it = ba.ToString();
         //   }
         //   else if (gt >= 84 && gt <= 90)
         //   {
         //       gt = gt - 7;
         //       char ba = (char)gt;
         //       it = ba.ToString();
         //   }
         //   else if (gt >= 48 && gt <= 52)
         //   {
         //       gt = gt + 2;
         //       char ba = (char)gt;
         //       it = ba.ToString();
         //   }
         //   else if (gt >= 53 && gt <= 57)
         //   {
         //       gt = gt - 2;
         //       char ba = (char)gt;
         //       it = ba.ToString();
         //   }
         
         //   int cain = 0;


         //   cain = at.Next(2, 60);

         //   n = imange.Substring(cain, 1);

         //   string w = ti + nn + it + n;

         //   string tii = (lines[0].Substring(8, 1));
         //   byte[] biitt = Encoding.ASCII.GetBytes(tii);
         //   string ttr = biitt[0].ToString();
         //   int ttg = int.Parse(ttr);

         //   if (ttg >= 97 && ttg <= 115)
         //   {
         //       ttg = ttg + 7;
         //       char ba = (char)ttg;
         //       tti = ba.ToString();
         //   }
         //   if (ttg >= 116 && ttg <= 122)
         //   {
         //       ttg = ttg - 7;
         //       char ba = (char)ttg;
         //       tti = ba.ToString();
         //   }
         //   if (ttg >= 65 && ttg <= 83)
         //   {
         //       ttg = ttg + 7;
         //       char ba = (char)ttg;
         //       tti = ba.ToString();
         //   }
         //   else if (ttg >= 84 && ttg <= 90)
         //   {
         //       ttg = ttg - 7;
         //       char ba = (char)ttg;
         //       tti = ba.ToString();
         //   }
         //   else if (ttg >= 48 && ttg <= 52)
         //   {
         //       ttg = ttg + 2;
         //       char ba = (char)ttg;
         //       tti = ba.ToString();
         //   }
         //   else if (ttg >= 53 && ttg <= 57)
         //   {
         //       ttg = ttg - 2;
         //       char ba = (char)ttg;
         //       tti = ba.ToString();
         //   }
          
         //   int cin = 0;


         //   cin = at.Next(2, 60);

         //   nm = imange.Substring(cin, 1);

         //   string djj = (lines[0].Substring(10, 1));
         //   byte[] biits = Encoding.ASCII.GetBytes(djj);
         //   string rrt = biits[0].ToString();
         //   int ggt = int.Parse(rrt);

         //   if (ggt >= 97 && ggt <= 115)
         //   {
         //       ggt = ggt + 7;
         //       char ba = (char)ggt;
         //       iti = ba.ToString();
         //   }
         //   if (ggt >= 116 && ggt <= 122)
         //   {
         //       ggt = ggt - 7;
         //       char ba = (char)ggt;
         //       iti = ba.ToString();
         //   }
         //   if (ggt >= 65 && ggt <= 83)
         //   {
         //       ggt = ggt + 7;
         //       char ba = (char)ggt;
         //       iti = ba.ToString();
         //   }
         //   else if (ggt >= 84 && ggt <= 90)
         //   {
         //       ggt = ggt - 7;
         //       char ba = (char)ggt;
         //       iti = ba.ToString();
         //   }
         //   else if (ggt >= 48 && ggt <= 52)
         //   {
         //       ggt = ggt + 2;
         //       char ba = (char)ggt;
         //       iti = ba.ToString();
         //   }
         //   else if (ggt >= 53 && ggt <= 57)
         //   {
         //       ggt = ggt - 2;
         //       char ba = (char)ggt;
         //       iti = ba.ToString();
         //   }
           
         //   int cv = 0;


         //   cv = at.Next(2, 60);

         //   nii = imange.Substring(cv, 1);

         //   string ww = tti + nm + iti + nii;

         //   string ttii = (lines[0].Substring(12, 1));
         //   byte[] biiitt = Encoding.ASCII.GetBytes(ttii);
         //   string tttr = biiitt[0].ToString();
         //   int tttg = int.Parse(tttr);

         //   if (tttg >= 97 && tttg <= 115)
         //   {
         //       tttg = tttg + 7;
         //       char ba = (char)tttg;
         //       ttti = ba.ToString();
         //   }
         //   if (tttg >= 116 && tttg <= 122)
         //   {
         //       ttg = ttg - 7;
         //       char ba = (char)tttg;
         //       ttti = ba.ToString();
         //   }
         //   if (tttg >= 65 && tttg <= 83)
         //   {
         //       tttg = tttg + 7;
         //       char ba = (char)tttg;
         //       ttti = ba.ToString();
         //   }
         //   else if (tttg >= 84 && tttg <= 90)
         //   {
         //       tttg = tttg - 7;
         //       char ba = (char)tttg;
         //       ttti = ba.ToString();
         //   }
         //   else if (tttg >= 48 && tttg <= 52)
         //   {
         //       tttg = tttg + 2;
         //       char ba = (char)tttg;
         //       ttti = ba.ToString();
         //   }
         //   else if (tttg >= 53 && tttg <= 57)
         //   {
         //       tttg = tttg - 2;
         //       char ba = (char)tttg;
         //       ttti = ba.ToString();
         //   }
         //   //string fff = (lines[0].Substring(13, 1));
         //   //nnm = "S";
         //   int cvv = 0;


         //   cvv = at.Next(2, 60);

         //   nnm = imange.Substring(cvv, 1);

         //   string djjj = (lines[0].Substring(14, 1));
         //   byte[] biitts = Encoding.ASCII.GetBytes(djjj);
         //   string rrrt = biitts[0].ToString();
         //   int gggt = int.Parse(rrrt);

         //   if (gggt >= 97 && gggt <= 115)
         //   {
         //       gggt = gggt + 7;
         //       char ba = (char)gggt;
         //       iii = ba.ToString();
         //   }
         //   if (gggt >= 116 && gggt <= 122)
         //   {
         //       ttg = ttg - 7;
         //       char ba = (char)gggt;
         //       iii = ba.ToString();
         //   }
         //   if (gggt >= 65 && gggt <= 83)
         //   {
         //       gggt = gggt + 7;
         //       char ba = (char)gggt;
         //       iii = ba.ToString();
         //   }
         //   else if (gggt >= 84 && gggt <= 90)
         //   {
         //       gggt = gggt - 7;
         //       char ba = (char)gggt;
         //       iii = ba.ToString();
         //   }
         //   else if (gggt >= 48 && gggt <= 52)
         //   {
         //       gggt = gggt + 2;
         //       char ba = (char)gggt;
         //       iii = ba.ToString();
         //   }
         //   else if (gggt >= 53 && gggt <= 57)
         //   {
         //       gggt = gggt - 2;
         //       char ba = (char)gggt;
         //       iii = ba.ToString();
         //   }
          
         //   int cfvv = 0;


         //   cfvv = at.Next(2, 60);

         //   nnii = imange.Substring(cfvv, 1);

         //   string www = ttti + nnm + iii + nnii;
            
            string cc = DateTime.Now.ToString("ddMMyyyy");
            string dd = "DLMSAEW";

          //  xxx = ww + www + v + w + cc + dd;
            string lst = split[2].ToString();
            xxx = split[0] + "@" + cc + dd;
             MessageBox.Show("New_License_key Generated Successfully");



             if (Directory.Exists(@"C:\AEWBCS\\Ordain_V1.1.10\\License\\License_key\\"))
             {
                 Directory.Delete(abz, true);
             }


             if (!Directory.Exists(@"C:\AEWBCS\\Ordain_V1.1.10\\License\\License_key\\"))
             {
                 Directory.CreateDirectory(@"C:\AEWBCS\\Ordain_V1.1.10\\License\\License_key\\");
             }
             string TextfileName = @"C:\AEWBCS\\Ordain_V1.1.10\\License\\License_key\\" + "LENKEY" + ".lbk";
             File.AppendAllText(TextfileName, Convert.ToString(xxx) + "\r\n");

             label2.Text = label2.Text + TextfileName;

             label2.Visible = true;
          MessageBox.Show("Saved New_License_key Successfully");
        }
        else
    {
        MessageBox.Show("Invalid Path please Enter Valid Path!!!!!!");
    }
          
        }
        string imange = "ASDFGHJKLPOIUYTREWQZXCVBNM087543218796qwertyuiopmnbvcxzasdfghjkl";
        Random at = new Random();
        private void button2_Click(object sender, EventArgs e)
        {
            if (textBox1.Text.Length == 4 && textBox2.Text.Length == 4 && textBox3.Text.Length == 4 && textBox4.Text.Length == 4)
            {
                string t1 = textBox1.Text.Substring(0, 4);
                string t2 = textBox2.Text.Substring(0, 4);
                string t3 = textBox3.Text.Substring(0, 4);
                string t4 = textBox4.Text.Substring(0, 4);
                string a = (textBox1.Text.Substring(0, 1));
                byte[] bytes = Encoding.ASCII.GetBytes(a);
                string abc = bytes[0].ToString();
                int xyz = int.Parse(abc);

                if (xyz >= 97 && xyz <= 115)
                {
                    xyz = xyz + 7;
                    char ab = (char)xyz;
                    g = ab.ToString();
                }
                if (xyz >= 116 && xyz <= 122)
                {
                    xyz = xyz - 7;
                    char ab = (char)xyz;
                    g = ab.ToString();
                }
                if (xyz >= 65 && xyz <= 83)
                {
                    xyz = xyz + 7;
                    char ab = (char)xyz;
                    g = ab.ToString();
                }
                else if (xyz >= 84 && xyz <= 90)
                {
                    xyz = xyz - 7;
                    char ab = (char)xyz;
                    g = ab.ToString();
                }
                else if (xyz >= 48 && xyz <= 52)
                {
                    xyz = xyz + 2;
                    char ab = (char)xyz;
                    g = ab.ToString();
                }
                else if (xyz >= 53 && xyz <= 57)
                {
                    xyz = xyz - 2;
                    char ab = (char)xyz;
                    g = ab.ToString();
                }
               // string b = (textBox1.Text.Substring(1, 1));
                int chain = 0;

              //  Random at = new Random();
                chain = at.Next(2, 60);

                bb = imange.Substring(chain, 1);
                //b = "D";
                string c = (textBox1.Text.Substring(2, 1));
                byte[] byt = Encoding.ASCII.GetBytes(c);
                string qw = byt[0].ToString();
                int rr = int.Parse(qw);

                if (rr >= 97 && rr <= 115)
                {
                    rr = rr + 7;
                    char ab = (char)rr;
                    qa = ab.ToString();
                }
                if (rr >= 116 && rr <= 122)
                {
                    rr = rr - 7;
                    char ab = (char)rr;
                    qa = ab.ToString();
                }
                if (rr >= 65 && rr <= 83)
                {
                    rr = rr + 7;
                    char ab = (char)rr;
                    qa = ab.ToString();
                }
                else if (rr >= 84 && rr <= 90)
                {
                    rr = rr - 7;
                    char ab = (char)rr;
                    qa = ab.ToString();
                }
                else if (rr >= 48 && rr <= 52)
                {
                    rr = rr + 2;
                    char ab = (char)rr;
                    qa = ab.ToString();
                }
                else if (rr >= 53 && rr <= 57)
                {
                    rr = rr - 2;
                    char ab = (char)rr;
                    qa = ab.ToString();
                }
               // string d = (textBox1.Text.Substring(3, 1));
                int china = 0;

              //  Random atb = new Random();
                china = at.Next(2, 60);

                df = imange.Substring(china, 1);
               // d = "S";
                string v = g + bb + qa + df;
                textBox7.Text = v.ToString();




                string t = textBox2.Text.Substring(0, 1);
                byte[] byts = Encoding.ASCII.GetBytes(t);
                string tr = byts[0].ToString();
                int tg = int.Parse(tr);

                if (tg >= 97 && tg <= 115)
                {
                    tg = tg + 7;
                    char ab = (char)tg;
                    ti = ab.ToString();
                }
                if (tg >= 116 && tg <= 122)
                {
                    tg = tg - 7;
                    char ab = (char)tg;
                    ti = ab.ToString();
                }

                if (tg >= 65 && tg <= 83)
                {
                    tg = tg + 7;
                    char ab = (char)tg;
                    ti = ab.ToString();
                }
                else if (tg >= 84 && tg <= 90)
                {
                    tg = tg - 7;
                    char ab = (char)tg;
                    ti = ab.ToString();
                }
                else if (tg >= 48 && tg <= 52)
                {
                    tg = tg + 2;
                    char ab = (char)tg;
                    ti = ab.ToString();
                }
                else if (tg >= 53 && tg <= 57)
                {
                    tg = tg - 2;
                    char ab = (char)tg;
                    ti = ab.ToString();
                }
                // string f = (textBox2.Text.Substring(1, 1));
                int chin = 0;

              
                chin = at.Next(2, 60);

                nn = imange.Substring(chin, 1);
                //nn = "L";

                string dj = (textBox2.Text.Substring(2, 1));
                byte[] bits = Encoding.ASCII.GetBytes(dj);
                string rt = bits[0].ToString();
                int gt = int.Parse(rt);

                if (gt >= 97 && gt <= 115)
                {
                    gt = gt + 7;
                    char ab = (char)gt;
                    it = ab.ToString();
                }
                if (gt >= 116 && gt <= 122)
                {
                    gt = gt - 7;
                    char ab = (char)gt;
                    it = ab.ToString();
                }
                if (gt >= 65 && gt <= 83)
                {
                    gt = gt + 7;
                    char ab = (char)gt;
                    it = ab.ToString();
                }
                else if (gt >= 84 && gt <= 90)
                {
                    gt = gt - 7;
                    char ab = (char)gt;
                    it = ab.ToString();
                }
                else if (gt >= 48 && gt <= 52)
                {
                    gt = gt + 2;
                    char ab = (char)gt;
                    it = ab.ToString();
                }
                else if (gt >= 53 && gt <= 57)
                {
                    gt = gt - 2;
                    char ab = (char)gt;
                    it = ab.ToString();
                }
                // string fi = (textBox2.Text.Substring(3, 1));
                int cain = 0;

               
                cain = at.Next(2, 60);

                n = imange.Substring(cain, 1);
                //n = "I";
                string w = ti + nn + it + n;
                textBox8.Text = w.ToString();


                string tii = (textBox3.Text.Substring(0, 1));
                byte[] biitt = Encoding.ASCII.GetBytes(tii);
                string ttr = biitt[0].ToString();
                int ttg = int.Parse(ttr);

                if (ttg >= 97 && ttg <= 115)
                {
                    ttg = ttg + 7;
                    char ab = (char)ttg;
                    tti = ab.ToString();
                }
                if (ttg >= 116 && ttg <= 122)
                {
                    ttg = ttg - 7;
                    char ab = (char)ttg;
                    tti = ab.ToString();
                }
                if (ttg >= 65 && ttg <= 83)
                {
                    ttg = ttg + 7;
                    char ab = (char)ttg;
                    tti = ab.ToString();
                }
                else if (ttg >= 84 && ttg <= 90)
                {
                    ttg = ttg - 7;
                    char ab = (char)ttg;
                    tti = ab.ToString();
                }
                else if (ttg >= 48 && ttg <= 52)
                {
                    ttg = ttg + 2;
                    char ab = (char)ttg;
                    tti = ab.ToString();
                }
                else if (ttg >= 53 && ttg <= 57)
                {
                    ttg = ttg - 2;
                    char ab = (char)ttg;
                    tti = ab.ToString();
                }
                //string ff = (textBox3.Text.Substring(1, 1));
                int cin = 0;

               
                cin = at.Next(2, 60);

                nm = imange.Substring(cin, 1);
                //nm = "M";

                string djj = (textBox3.Text.Substring(2, 1));
                byte[] biits = Encoding.ASCII.GetBytes(djj);
                string rrt = biits[0].ToString();
                int ggt = int.Parse(rrt);

                if (ggt >= 97 && ggt <= 115)
                {
                    ggt = ggt + 7;
                    char ab = (char)ggt;
                    iti = ab.ToString();
                }
                if (ggt >= 116 && ggt <= 122)
                {
                    ggt = ggt - 7;
                    char ab = (char)ggt;
                    iti = ab.ToString();
                }
                if (ggt >= 65 && ggt <= 83)
                {
                    ggt = ggt + 7;
                    char ab = (char)ggt;
                    iti = ab.ToString();
                }
                else if (ggt >= 84 && ggt <= 90)
                {
                    ggt = ggt - 7;
                    char ab = (char)ggt;
                    iti = ab.ToString();
                }
                else if (ggt >= 48 && ggt <= 52)
                {
                    ggt = ggt + 2;
                    char ab = (char)ggt;
                    iti = ab.ToString();
                }
                else if (ggt >= 53 && ggt <= 57)
                {
                    ggt = ggt - 2;
                    char ddv = (char)ggt;
                    iti = ddv.ToString();
                }
                //  string ffi = (textBox3.Text.Substring(3, 1));
                int cv = 0;

               
                cv = at.Next(2, 60);

                nii = imange.Substring(cv, 1);
                //nii = "D";

                string ww = tti + nm + iti + nii;
                textBox5.Text = ww.ToString();



                string ttii = (textBox4.Text.Substring(0, 1));
                byte[] biiitt = Encoding.ASCII.GetBytes(ttii);
                string tttr = biiitt[0].ToString();
                int tttg = int.Parse(tttr);
                if (tttg >= 97 && tttg <= 115)
                {
                    tttg = tttg + 7;
                    char ab = (char)tttg;
                    ttti = ab.ToString();
                }
                if (tttg >= 116 && tttg <= 122)
                {
                    tttg = tttg - 7;
                    char ab = (char)tttg;
                    ttti = ab.ToString();
                }
                if (tttg >= 65 && tttg <= 83)
                {
                    tttg = tttg + 7;
                    char ab = (char)tttg;
                    ttti = ab.ToString();
                }
                else if (tttg >= 84 && tttg <= 90)
                {
                    tttg = tttg - 7;
                    char bbba = (char)tttg;
                    ttti = bbba.ToString();
                }
                else if (tttg >= 48 && tttg <= 52)
                {
                    tttg = tttg + 2;
                    char bbba = (char)tttg;
                    ttti = bbba.ToString();
                }
                else if (tttg >= 53 && tttg <= 57)
                {
                    tttg = tttg - 2;
                    char bbba = (char)tttg;
                    ttti = bbba.ToString();
                }
                //  string fff = (textBox4.Text.Substring(1, 1));
                int cvv = 0;

               
                cvv = at.Next(2, 60);

                nnm = imange.Substring(cvv, 1);
                //nnm = "S";

                string djjj = (textBox4.Text.Substring(2, 1));
                byte[] biitts = Encoding.ASCII.GetBytes(djjj);
                string rrrt = biitts[0].ToString();
                int gggt = int.Parse(rrrt);

                if (gggt >= 97 && gggt <= 115)
                {
                    gggt = gggt + 7;
                    char ab = (char)gggt;
                    iii = ab.ToString();
                }
                if (gggt >= 116 && gggt <= 122)
                {
                    gggt = gggt - 7;
                    char ab = (char)gggt;
                    iii = ab.ToString();
                }
                if (gggt >= 65 && gggt <= 83)
                {
                    gggt = gggt + 7;
                    char ab = (char)gggt;
                    iii = ab.ToString();
                }
                else if (gggt >= 84 && gggt <= 90)
                {
                    gggt = gggt - 7;
                    char ab = (char)gggt;
                    iii = ab.ToString();
                }
                else if (gggt >= 48 && gggt <= 52)
                {
                    gggt = gggt + 2;
                    char ab = (char)gggt;
                    iii = ab.ToString();
                }
                else if (gggt >= 53 && gggt <= 57)
                {
                    gggt = gggt - 2;
                    char ddvv = (char)gggt;
                    iii = ddvv.ToString();
                }
                // string ffii = (textBox4.Text.Substring(3, 1));
                int cfvv = 0;

               
                cfvv = at.Next(2, 60);

                nnii = imange.Substring(cfvv, 1);
              //  //nnii = "D";
                string cc = DateTime.Now.ToString("ddMMyyyy");
                string dd = "DLMSAEW";

                string www = ttti + nnm + iii + nnii;
                textBox6.Text = www.ToString();

                string deep = textBox5.Text + textBox6.Text + textBox7.Text + textBox8.Text + cc + dd;
                //string abii = (@"C:\AEWBCSLicense\\License_key\\");
                string abii = (@"C:\AEWBCS\\Ordain_V1.1.10\\License\\License_key\\");

                if (Directory.Exists(@"C:\AEWBCS\\Ordain_V1.1.10\\License\\License_key\\"))
                {
                    Directory.Delete(abii, true);
                }

                if (!Directory.Exists(@"C:\AEWBCS\\Ordain_V1.1.10\\License\\License_key\\"))
                {
                    Directory.CreateDirectory(@"C:\AEWBCS\\Ordain_V1.1.10\\License\\License_key\\");
                }
                string TextfileName = @"C:\AEWBCS\\Ordain_V1.1.10\\License\\License_key\\" + "LENKEY" + ".lbk";
                File.AppendAllText(TextfileName, Convert.ToString(deep) + "\r\n");

                label2.Text = label2.Text+TextfileName;
               
                label2.Visible = true;
                MessageBox.Show("Saved New_License_key Successfully");
                textBox5.Clear();
                textBox6.Clear();
                textBox7.Clear();
                textBox8.Clear();
            }
            else
            {
                MessageBox.Show("Please type a Valid Licence_key");
                label2.Text = label2.Text;
            }
            
           
        }

        private void textBox1_TextChanged(object sender, EventArgs e)
        {
            if (textBox1.Text.Length == 4)
            {
                textBox2.Focus();
            }
            //if (textBox4.Text.Length(textBox4.Text.Length - 1) && textBox4.Text.Length == null)
            //{
            //}
        }

        private void textBox2_TextChanged(object sender, EventArgs e)
        {
            if (textBox2.Text.Length == 4)
            {
                textBox3.Focus();
            }
        }

        private void textBox3_TextChanged(object sender, EventArgs e)
        {
            if (textBox3.Text.Length == 4)
            {
                textBox4.Focus();
            }
        }

        private void label1_Click(object sender, EventArgs e)
        {
           
        }

        private void textBox4_TextChanged(object sender, EventArgs e)
        {

        }
       
        private void button3_Click(object sender, EventArgs e)
        {
           
        }

        
    }
}

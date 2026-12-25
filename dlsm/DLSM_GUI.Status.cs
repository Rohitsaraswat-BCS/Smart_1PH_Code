using System;

namespace dlsm
{
    // progressBar1 ka Designer event is method se juda hai.
    //  - Optical download (jisme hooks lage hain): backend ke fake progressBar1.Value (10-10 ke steps, beech me 100)
    //    ab bar/label ko affect nahi karte; sab kuch DLSM_GUI.Progress.cs se control hota hai.
    //  - Baaki modes (GPRS/GSM, jab tak hooks nahi lagte): purana tareeka - Value se hi label chalta hai.
    public partial class DLSM_GUI
    {
        private int _legacyPct = 0;

        private void progressBar1_ProgressChanged(object sender, EventArgs e)
        {
            if (!_pgLegacy) return;

            int v = progressBar1.Value;
            if (v <= 0)
            {
                _legacyPct = 0;
                label11.Text = "";
                return;
            }

            _legacyPct = (v >= 100) ? 100 : Math.Max(_legacyPct, Math.Min(v, 99));
            label11.Visible = true;
            label11.Text = (_legacyPct >= 100) ? "Download completed - 100%" : "Reading " + ActProfilesText() + "... " + _legacyPct + "%";
            label11.Update();
        }

        // Hex / traffic log (richTextBox1) ke liye do kaam, har nayi line par:
        //   1) naye text ka colour off-white kar do, taaki ye log optical wale (textBox2) jaisa hi dikhe
        //   2) caret end par le jaake scroll kar do, taaki sabse latest line hamesha dikhti rahe
        // Designer me is control ka TextChanged event is method se juda hai.
        private int _logDone = 0;      // itne text ka colour pehle hi set ho chuka hai
        private bool _logBusy = false; // colour badalne se ye event dobara na chal jaye, uske liye

        private void richTextBox1_TextChanged(object sender, EventArgs e)
        {
            if (_logBusy) return;
            _logBusy = true;
            try
            {
                int len = richTextBox1.TextLength;

                // sirf naye hisse ka colour badlo; poora log har baar badalna bahut slow pad jaata hai
                if (len > _logDone)
                {
                    richTextBox1.Select(_logDone, len - _logDone);
                    richTextBox1.SelectionColor = richTextBox1.ForeColor;
                }
                _logDone = len;   // log clear hone par len 0 aayega, to ye apne aap 0 ho jayega

                richTextBox1.SelectionStart = len;
                richTextBox1.SelectionLength = 0;
                richTextBox1.ScrollToCaret();
            }
            finally
            {
                _logBusy = false;
            }
        }
    }
}

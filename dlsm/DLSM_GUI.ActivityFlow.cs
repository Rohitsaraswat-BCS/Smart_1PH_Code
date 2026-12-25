using System;
using System.Collections.Generic;

namespace dlsm
{
    // Download ke milestones ke liye chhote helpers (backend me sirf ek-ek line lagti hai)
    public partial class DLSM_GUI
    {
        private string ActModeText()
        {
            if (checkBox7.Checked) return "Optical";
            if (checkBox8.Checked) return "GPRS";
            return "";
        }

        private string ActProfilesText()
        {
            if (checkBox6.Checked) return "All profiles";

            List<string> names = new List<string>();
            if (checkBox1.Checked) names.Add("Instant");
            if (checkBox2.Checked) names.Add("Billing");
            if (checkBox3.Checked) names.Add("Tamper");
            if (checkBox4.Checked) names.Add("DayLoad");
            if (checkBox5.Checked) names.Add("BlockLoad");

            return names.Count == 0 ? "No profile" : string.Join(" + ", names.ToArray());
        }

        // Har naye download ke shuru me: log saaf, progress 0%, pehli line
        public void ActStartDownload()
        {
            ClearActivity();
            ProgStart();
            string mode = ActModeText();
            ActInfo("Download started - " + ActProfilesText() + (mode.Length > 0 ? " (" + mode + ")" : ""));
        }

        // Ek stage: sirf label/bar par us stage ka % ("Association (SNRM + AARQ)... 5%"); log me nahi likhta
        public void ActStage(string message, int percent)
        {
            ProgPhase(message, percent);
        }

        // try/finally ke andar: agar download bina ActDone/ActErr ke beech me hi ruk gaya (exception), to use fail dikha do
        public void ActEndCheck()
        {
            if (_pgActive) ActErr("Download stopped unexpectedly");
        }

        // Download khatam: true = poora hua (100%), false = incomplete (red line)
        public void ActDone(bool ok)
        {
            if (ok) ProgFinish();
            else ActErr("Download incomplete - some data could not be read");
        }
    }
}

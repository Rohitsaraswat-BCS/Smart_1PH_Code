using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Windows.Forms;

namespace dlsm
{
    // Download ka asli progress model:
    //   * kaunsa profile abhi download ho raha hai (Instant / Billing / Tamper / DayLoad / BlockLoad / Meter details)
    //   * % (bar + label11) - object list ke hisaab se, backend ke fake progressBar1.Value se nahi
    //   * itna data aa gaya (bytes) - profile ke hisaab se, log me har profile ki ek hi line
    // Backend me sirf chhote hook lagte hain: ProgPhase / ProgBegin / ProgObject / ProgRx / ProgReadDone / ProgSave
    public partial class DLSM_GUI
    {
        // ---- % ka hisaab (yahin se tune kar sakte ho) ----
        private const int PgReadStart = 12;   // object list milne ke baad % yahan se shuru
        private const int PgReadEnd = 88;     // saare objects padh liye -> yahan tak
        private const int PgSaveEnd = 99;     // database me save hone ke baad -> yahan tak (100 sirf completion par)

        // Har object par lagbhag kitne second lagte hain (aapke meter ke asli log se, Optical).
        // Bar in seconds ke hisaab se chalta hai, isliye jo object der lagata hai (jaise Billing profile) us par bar bhi
        // utni der chalta dikhta hai. Meter/baud alag ho to app khud speed seekh kar adjust kar leta hai.
        private static double PgExpectedSec(string ff, string profile)
        {
            switch (profile)
            {
                case "Instant": return 1.0;
                case "Billing": return (ff != null && ff.Contains("Class7v1")) ? 4.5 : 1.3;   // profile generic bhaari, calendar/schedule halke
                case "Tamper": return 2.6;
                case "DayLoad": return 1.5;
                case "BlockLoad": return 1.5;
                default: return 0.6;    // Meter details
            }
        }

        private static readonly string[] PgAlwaysClass1 = {
            "1.0.9.8.250.255",
            "0.0.0.2.129.255",
            "0.0.94.91.15.255",
            "0.128.169.128.128.255",
            "1.0.96.5.0.255",
            "0.0.94.96.19.255",
            "0.0.94.96.1.255",
            "1.0.96.5.1.255",
            "1.0.96.5.2.255",
            "0.0.42.0.0.255",
            "0.0.96.1.0.255",
            "0.0.96.1.2.255",
            "0.0.96.1.1.255",
            "1.0.94.91.0.255",
            "1.0.0.2.0.255",
            "0.0.94.91.9.255",
            "0.0.94.91.11.255",
            "0.0.94.91.12.255",
            "0.0.96.1.4.255",
            "1.0.0.8.0.255",
            "1.0.0.8.4.255",
            "0.0.1.0.0.255"
        };

        private static readonly string[] PgAllList = {
            "Class20v0",
            "0.0.0.2.129.255",
            "0.0.94.91.15.255",
            "0.128.169.128.128.255",
            "Class22v0",
            "Class8v0",
            "1.0.96.5.0.255",
            "1.0.94.91.0.255",
            "1.0.94.91.3.255",
            "1.0.98.1.0.255",
            "1.0.94.91.6.255",
            "1.0.98.2.0.255",
            "1.0.94.91.128.255",
            "0.0.42.0.0.255",
            "0.0.96.1.0.255",
            "0.0.96.1.1.255",
            "1.0.0.2.0.255",
            "0.0.94.91.9.255",
            "0.0.94.91.11.255",
            "0.0.94.91.12.255",
            "0.0.96.1.4.255",
            "1.0.0.8.0.255",
            "1.0.0.8.4.255",
            "0.0.1.0.0.255",
            "1.0.99.1.0.255",
            "1.0.94.91.4.255",
            "1.0.99.2.0.255",
            "1.0.94.91.5.255",
            "1.0.94.91.7.255",
            "0.0.99.98.0.255",
            "0.0.99.98.1.255",
            "0.0.99.98.2.255",
            "0.0.99.98.3.255",
            "0.0.99.98.4.255",
            "0.0.99.98.5.255",
            "0.0.99.98.6.255"
        };

        private class PgItem
        {
            public bool Read;
            public string Profile;
            public double Weight;   // is object ka andaza (second)
            public double Before;   // is object se pehle ke saare objects ka andaza (second)
        }

        // Ek profile ka poora hisaab (ek profile ke objects list me alag-alag jagah bikhre ho sakte hain)
        private class PgProf
        {
            public string Name;
            public int Last;        // list me is profile ka aakhri object
            public long Bytes;      // ab tak aaya data (poore ho chuke objects ka)
            public long Ms;         // is profile par laga kul waqt
            public bool Started;
            public bool Done;
        }

        // ---- state ----
        private bool _pgActive;
        private bool _pgLegacy;                  // true: is mode me abhi hooks nahi lage (GPRS/GSM) -> purana progressBar1.Value wala tareeka
        private int _pgPct;
        private string _pgText = "";
        private string _pgFinal = null;          // "Download completed - 100%" / "Failed - ..."
        private bool _pgShowBytes;
        private PgItem[] _pgItems;
        private Dictionary<string, PgProf> _pgProfs = new Dictionary<string, PgProf>();
        private List<string> _pgOrder = new List<string>();   // profiles pehli baar dikhne ke order me
        private double _pgTotalW;
        private PgItem _pgCurItem;
        private PgProf _pgCurProf;
        private long _pgObjBytes;                // abhi wale object ka data
        private long _pgObjStartMs;
        private double _pgActualDoneMs;         // poore ho chuke objects par asli waqt
        private double _pgExpectedDoneMs;       // unka andaza (PgExpectedSec) - dono ka ratio = meter ki speed
        private double _pgSpeed = 1.0;          // 1.0 = andaze jitni, 2.0 = meter andaze se 2 guna dheema
        private long _pgTotalBytes;
        private Stopwatch _pgClock;
        private long _pgLastUi = -1000;
        private long _pgLastLog = -1000;
        private bool _pgSaving;

        // ---------------------------------------------------------------- classification
        private static bool PgHasAny(string ff, string[] list)
        {
            for (int i = 0; i < list.Length; i++)
                if (ff.Contains(list[i])) return true;
            return false;
        }

        // Backend ke datast wale logic ki copy: ye object padha jayega ya nahi + kis profile ka hai
        private void PgClassify(string ff, out bool read, out string profile)
        {
            read = false;
            profile = "Meter parameters";
            if (ff == null) return;

            // hamesha padhe jaane wale objects
            if (ff.Contains("Class1v0") && PgHasAny(ff, PgAlwaysClass1)) read = true;
            if (ff.Contains("Class45v0") && ff.Contains("0.0.25.4.0.255")) read = true;
            if (ff.Contains("Class8v1")) read = true;
            if (ff.Contains("Class22v0")) read = true;
            if (ff.Contains("Class23v3") && ff.Contains("0.0.25.9.0.255")) read = true;
            if (ff.Contains("Class8v0")) read = true;
            if (ff.Contains("Class70v0")) read = true;
            if (ff.Contains("Class48v4") && ff.Contains("0.0.25.7.0.255")) read = true;

            bool isInstant = ff.Contains("1.0.94.91.0.255") || ff.Contains("1.0.94.91.3.255");
            bool isBilling = ff.Contains("1.0.98.1.0.255") || ff.Contains("1.0.94.91.6.255") || ff.Contains("1.0.98.2.0.255")
                             || ff.Contains("1.0.94.91.128.255") || ff.Contains("Class20v0") || ff.Contains("Class22v0");
            bool isTamper = ff.Contains("1.0.94.91.7.255") || ff.Contains("0.0.99.98.0.255") || ff.Contains("0.0.99.98.1.255")
                            || ff.Contains("0.0.99.98.2.255") || ff.Contains("0.0.99.98.3.255") || ff.Contains("0.0.99.98.4.255")
                            || ff.Contains("0.0.99.98.5.255") || ff.Contains("0.0.99.98.6.255");
            bool isDay = ff.Contains("1.0.99.2.0.255") || ff.Contains("1.0.94.91.5.255");
            bool isBlock = ff.Contains("1.0.99.1.0.255") || ff.Contains("1.0.94.91.4.255");

            bool all = checkBox6.Checked;
            if (!all)
            {
                if (isInstant && checkBox1.Checked) read = true;
                if (isBilling && checkBox2.Checked) read = true;
                if (isTamper && checkBox3.Checked) read = true;
                if (isDay && checkBox4.Checked) read = true;
                if (isBlock && checkBox5.Checked) read = true;
            }
            else
            {
                if (PgHasAny(ff, PgAllList)) read = true;
            }

            // in classes ko backend padhta hi nahi
            if (ff.Contains("Class15v0") || ff.Contains("Class15v1") || ff.Contains("Class23v1") || ff.Contains("Class18v1"))
                read = false;

            if (isInstant && (all || checkBox1.Checked)) profile = "Instant";
            else if (isBilling && (all || checkBox2.Checked)) profile = "Billing";
            else if (isTamper && (all || checkBox3.Checked)) profile = "Tamper";
            else if (isDay && (all || checkBox4.Checked)) profile = "DayLoad";
            else if (isBlock && (all || checkBox5.Checked)) profile = "BlockLoad";
        }

        // ---------------------------------------------------------------- text helpers
        // 679 Bytes / 1.4 KB / 2.31 MB
        private static string PgSize(long bytes)
        {
            if (bytes < 1024) return bytes + (bytes == 1 ? " Byte" : " Bytes");
            if (bytes < 1024 * 1024) return (bytes / 1024.0).ToString("0.0") + " KB";
            return (bytes / (1024.0 * 1024.0)).ToString("0.00") + " MB";
        }

        // 13 Sec. / 1 Min 05 Sec.
        private static string PgSpan(long ms)
        {
            long s = (ms + 500) / 1000;
            if (s < 60) return s + " Sec.";
            return (s / 60) + " Min " + (s % 60).ToString("00") + " Sec.";
        }

        private static string PgStripDots(string t)
        {
            if (t == null) return "";
            t = t.Trim();
            while (t.EndsWith(".")) t = t.Substring(0, t.Length - 1);
            return t;
        }

        // log/label me dikhne wala naam
        private static string PgName(string profile)
        {
            return profile == "Meter parameters" ? "Meter info" : profile;
        }

        // log me: "Billing profile" / "Meter info"
        private static string PgLogName(string profile)
        {
            return profile == "Meter parameters" ? "Meter info" : profile + " profile";
        }

        // ---------------------------------------------------------------- UI (bar + label11)
        private void ProgSetPct(int pct)
        {
            if (pct > 99) pct = 99;          // 100 sirf ProgFinish() se
            if (pct > _pgPct) _pgPct = pct;  // % kabhi peeche nahi jaata
        }

        private void ProgRefresh(bool force)
        {
            if (progressBar1 == null || label11 == null || label11.IsDisposed) return;

            if (InvokeRequired)
            {
                try { BeginInvoke(new MethodInvoker(delegate { ProgRefresh(true); })); } catch (Exception) { }
                return;
            }

            long now = _pgClock != null ? _pgClock.ElapsedMilliseconds : 0;
            if (!force && now - _pgLastUi < 120) return;
            _pgLastUi = now;

            progressBar1.ExternalMode = true;
            progressBar1.Percent = _pgPct;

            string t;
            if (_pgFinal != null) t = _pgFinal;
            else
            {
                t = _pgText + "... " + _pgPct + "%";
                if (_pgShowBytes && _pgCurProf != null)
                {
                    long bytes = _pgCurProf.Bytes + _pgObjBytes;
                    if (bytes > 0) t += "  (" + PgSize(bytes) + ")";
                }
            }

            label11.Visible = true;
            label11.Text = t;
            label11.Update();   // UI thread busy ho tab bhi turant dikhe
        }

        // Abhi wale object ke andar ka % : uske andaze ke waqt ke hisaab se dheere-dheere badhta hai (kabhi poora nahi bharta)
        private void PgUpdateReadPct()
        {
            if (_pgCurItem == null || _pgTotalW <= 0) return;
            double expectedMs = Math.Max(300.0, _pgCurItem.Weight * 1000.0 * _pgSpeed);
            double elapsed = _pgClock.ElapsedMilliseconds - _pgObjStartMs;
            // frac dheere-dheere 1 ki taraf badhta hai par use chhuta kabhi nahi.
            // Isliye object apne andaze se kitna bhi lamba chale, % rukta nahi - bas dheema hota jaata hai.
            double frac = elapsed / (elapsed + expectedMs);
            if (frac > 0.97) frac = 0.97;
            double pos = _pgCurItem.Before + _pgCurItem.Weight * frac;
            ProgSetPct((int)(PgReadStart + (PgReadEnd - PgReadStart) * pos / _pgTotalW));
        }

        // ---------------------------------------------------------------- log lines (har profile ki sirf ek line)
        //   active  (blue)  : "Billing profile - downloading... 679 Bytes"
        //   paused  (grey)  : "Billing profile - 679 Bytes downloaded so far"   (backend beech me dusre profile par chala gaya)
        //   final   (green) : "Billing profile downloaded - 5.9 KB in 25 Sec."
        private const int PgActive = 0, PgPaused = 1, PgFinal = 2;

        private void PgLogProfile(PgProf p, int state)
        {
            string name = PgLogName(p.Name);
            long bytes = p.Bytes + (p == _pgCurProf ? _pgObjBytes : 0);
            long ms = p.Ms + (p == _pgCurProf ? _pgClock.ElapsedMilliseconds - _pgObjStartMs : 0);

            if (state == PgFinal)
                AppendActivityKeyed(p.Name, name + " downloaded - " + PgSize(bytes) + " in " + PgSpan(ms), ActivityLevel.Success);
            else if (state == PgPaused)
                AppendActivityKeyed(p.Name, name + " - " + PgSize(bytes), ActivityLevel.Info);
            else if (bytes > 0)
                AppendActivityKeyed(p.Name, name + " - downloading... " + PgSize(bytes), ActivityLevel.Progress);
            else
                AppendActivityKeyed(p.Name, name + " - downloading...", ActivityLevel.Progress);
        }

        private void PgFinishProfile(PgProf p)
        {
            if (p == null || p.Done) return;
            p.Done = true;
            PgLogProfile(p, PgFinal);
            _pgTotalBytes += p.Bytes;
        }

        // Current object band: uska data/waqt uske profile me jod do
        private void PgCloseObject()
        {
            if (_pgCurProf == null) return;
            long now = _pgClock.ElapsedMilliseconds;
            long dur = now - _pgObjStartMs;
            _pgCurProf.Bytes += _pgObjBytes;
            _pgCurProf.Ms += dur;

            // meter ki asli speed seekho (bahut chhote objects ko ginti me na lo)
            if (_pgCurItem != null && _pgCurItem.Weight > 0 && dur > 50)
            {
                _pgActualDoneMs += dur;
                _pgExpectedDoneMs += _pgCurItem.Weight * 1000.0;
                double sp = _pgActualDoneMs / _pgExpectedDoneMs;
                _pgSpeed = sp < 0.2 ? 0.2 : (sp > 5.0 ? 5.0 : sp);
            }

            _pgObjBytes = 0;
        }

        // ---------------------------------------------------------------- public hooks
        // Naya download (ActStartDownload se apne aap)
        private void ProgStart()
        {
            // Abhi hooks sirf Optical download me lage hain; baaki modes purane tareeke se chalte rahenge
            _pgLegacy = !(checkBox7.Checked || checkBox8.Checked);   // Optical + GPRS/IP dono me naya progress model
            if (_pgLegacy)
            {
                _pgActive = false;
                progressBar1.ExternalMode = false;
                _legacyPct = 0;
                label11.Text = "";
                return;
            }

            _pgActive = true;
            _pgPct = 0;
            _pgText = "Connecting";
            _pgFinal = null;
            _pgShowBytes = false;
            _pgItems = null;
            _pgProfs = new Dictionary<string, PgProf>();
            _pgOrder = new List<string>();
            _pgTotalW = 0;
            _pgCurItem = null;
            _pgCurProf = null;
            _pgObjBytes = 0;
            _pgObjStartMs = 0;
            _pgActualDoneMs = 0;
            _pgExpectedDoneMs = 0;
            _pgSpeed = 1.0;
            _pgTotalBytes = 0;
            _pgSaving = false;
            _pgLastUi = -1000;
            _pgLastLog = -1000;
            _pgClock = Stopwatch.StartNew();
            ProgRefresh(true);
        }

        // Stage ka naam + % (jaise "Reading object list", 8)
        public void ProgPhase(string text, int percent)
        {
            if (!_pgActive) return;
            _pgText = PgStripDots(text);
            _pgShowBytes = false;
            ProgSetPct(percent);
            ProgRefresh(true);
        }

        // Object list mil gayi: har object ka hisaab pehle hi laga lete hain (log me isse kuch nahi likhte)
        public void ProgBegin(string[] objectList)
        {
            if (!_pgActive || objectList == null) return;

            _pgItems = new PgItem[objectList.Length];
            double before = 0;
            for (int i = 0; i < objectList.Length; i++)
            {
                PgItem it = new PgItem();
                bool read;
                string profile;
                PgClassify(objectList[i], out read, out profile);
                it.Read = read;
                it.Profile = profile;
                it.Weight = read ? PgExpectedSec(objectList[i], profile) : 0;
                it.Before = before;
                before += it.Weight;
                _pgItems[i] = it;

                if (read)
                {
                    PgProf p;
                    if (!_pgProfs.TryGetValue(profile, out p))
                    {
                        p = new PgProf();
                        p.Name = profile;
                        _pgProfs[profile] = p;
                    }
                    p.Last = i;   // aakhri padha jaane wala object
                }
            }
            _pgTotalW = before;

            _pgText = "Reading meter data";
            ProgSetPct(PgReadStart);
            ProgRefresh(true);
        }

        // Backend ne ek object padhna shuru kiya
        public void ProgObject(string ff, int index)
        {
            if (!_pgActive) return;

            PgItem it = (_pgItems != null && index >= 0 && index < _pgItems.Length) ? _pgItems[index] : null;
            string profile;
            if (it != null) profile = it.Profile;
            else { bool r; PgClassify(ff, out r, out profile); }

            // pichhla object band, uska hisaab uske profile me
            PgProf prev = _pgCurProf;
            PgCloseObject();

            // jin profiles ke saare objects nikal chuke, unki line "received" ho jaati hai
            foreach (string name in _pgOrder.ToArray())
            {
                PgProf q = _pgProfs[name];
                if (!q.Done && q.Started && q.Last < index) PgFinishProfile(q);
            }

            PgProf p;
            if (!_pgProfs.TryGetValue(profile, out p))
            {
                p = new PgProf();
                p.Name = profile;
                p.Last = index;
                _pgProfs[profile] = p;
            }
            if (!p.Started)
            {
                p.Started = true;
                _pgOrder.Add(profile);
            }

            // jis profile ko chhod rahe hain wo abhi adhoora hai (uske objects list me aage aur hain) -> grey
            if (prev != null && prev != p && !prev.Done)
                PgLogProfile(prev, PgPaused);

            _pgCurProf = p;
            _pgCurItem = it;
            _pgObjBytes = 0;
            _pgObjStartMs = _pgClock.ElapsedMilliseconds;

            PgLogProfile(p, PgActive);

            _pgText = "Reading " + PgName(profile);
            _pgShowBytes = true;
            PgUpdateReadPct();
            ProgRefresh(true);
        }

        // Meter se ek response frame aaya (bytes = frame ke bytes)
        public void ProgRx(int bytes)
        {
            if (!_pgActive || _pgCurProf == null) return;
            _pgObjBytes += bytes;

            PgUpdateReadPct();

            long now = _pgClock.ElapsedMilliseconds;
            if (now - _pgLastLog >= 700)
            {
                _pgLastLog = now;
                PgLogProfile(_pgCurProf, PgActive);
            }
            ProgRefresh(false);
        }

        // Ek lamba object (jaise BlockLoad) block-by-block aa raha ho to beech-beech me bar/label ko hilate rehna,
        // warna naya object shuru hone tak % wahin ruka dikhta hai.
        public void ProgTick()
        {
            if (!_pgActive || _pgCurProf == null) return;
            PgUpdateReadPct();
            ProgRefresh(false);
        }

        // Saare objects padh liye (loop khatam)
        public void ProgReadDone()
        {
            if (!_pgActive) return;
            PgCloseObject();
            foreach (string name in _pgOrder.ToArray()) PgFinishProfile(_pgProfs[name]);
            _pgCurProf = null;
            _pgCurItem = null;
            _pgText = "Saving data";
            _pgShowBytes = false;
            ProgSetPct(PgReadEnd);
            ProgRefresh(true);
        }

        // Database me save ho raha hai: done/total = asli count, isliye % bilkul sahi
        public void ProgSave(string what, int done, int total, int perRecord)
        {
            if (!_pgActive || total <= 0) return;

            if (!_pgSaving)
            {
                _pgSaving = true;
                _pgText = "Saving " + what;
                _pgShowBytes = false;
            }

            ProgSetPct((int)(PgReadEnd + (PgSaveEnd - PgReadEnd) * (double)done / total));
            ProgRefresh(done >= total);

            if (done >= total)
            {
                int records = perRecord > 0 ? total / perRecord : total;
                ActOk(what + " profile saved - " + records.ToString("N0") + " records");
                _pgSaving = false;
            }
        }

        // Download poora hua: 100%
        public void ProgFinish()
        {
            if (!_pgActive) return;
            PgCloseObject();
            foreach (string name in _pgOrder.ToArray()) PgFinishProfile(_pgProfs[name]);
            long ms = _pgClock.ElapsedMilliseconds;
            _pgPct = 100;
            _pgFinal = "Download completed - 100%";
            _pgActive = false;
            ActOk("Download completed - " + PgSize(_pgTotalBytes) + " in " + PgSpan(ms));
            _pgLastUi = -1000;
            ProgRefresh(true);
        }

        // Download fail (ActErr se apne aap): bar wahi ruk jaata hai, adhoori profile ki line red
        public void ProgFail(string message)
        {
            if (!_pgActive) return;
            _pgActive = false;

            PgCloseObject();
            foreach (string name in _pgOrder.ToArray())
            {
                PgProf p = _pgProfs[name];
                if (p.Started && !p.Done)
                    AppendActivityKeyed(p.Name, PgLogName(p.Name) + " - incomplete (" + PgSize(p.Bytes) + " downloaded)", ActivityLevel.Error);
            }

            // lamba error text label me kat jaata hai, isliye yahan chhota kar lete hain
            string shortmsg = PgStripDots(message);
            if (shortmsg.Length > 55) shortmsg = shortmsg.Substring(0, 52) + "...";
            _pgFinal = "Failed - " + shortmsg;
            _pgLastUi = -1000;
            ProgRefresh(true);
        }
    }
}
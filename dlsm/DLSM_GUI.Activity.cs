using System;
using System.Collections.Generic;
using System.Drawing;
using System.Windows.Forms;

namespace dlsm
{
    public enum ActivityLevel
    {
        Info,       // normal step        (light grey)
        Success,    // done / OK          (green)
        Warning,    // retry / incomplete (amber)
        Error,      // failed             (red)
        Progress    // downloading...     (blue)
    }

    // Activity log (richTextBox2): "Association ho raha hai", "Instant profile download ho rahi hai" jaise messages.
    // Raw hex data pehle jaisa textBox2 me hi jayega, is file ko us se koi lena-dena nahi.
    public partial class DLSM_GUI
    {
        private const int ActivityMaxLines = 1500;   // itni lines ke baad sabse purani lines hat jayengi
        private int _actLiveStart = -1;              // "live" line (jo badalti rehti hai) ki shuruat ka index

        // Keyed lines: ek naam (key) ki ek hi line, baar-baar us jagah par hi badalti hai (jaise har profile ki line)
        private Dictionary<string, int> _actKeyStart = new Dictionary<string, int>();
        private Dictionary<string, int> _actKeyLen = new Dictionary<string, int>();
        private Dictionary<string, string> _actKeyStamp = new Dictionary<string, string>();

        private static Color ActivityColor(ActivityLevel level)
        {
            switch (level)
            {
                case ActivityLevel.Success:  return Color.FromArgb(52, 211, 153);
                case ActivityLevel.Warning:  return Color.FromArgb(251, 191, 36);
                case ActivityLevel.Error:    return Color.FromArgb(248, 113, 113);
                case ActivityLevel.Progress: return Color.FromArgb(96, 165, 250);
                default:                     return Color.FromArgb(209, 213, 219);
            }
        }

        private static string ActivityStamp()
        {
            return "[" + DateTime.Now.ToString("HH:mm:ss") + "] ";
        }

        private void ActivityScrollEnd()
        {
            richTextBox2.SelectionStart = richTextBox2.TextLength;
            richTextBox2.ScrollToCaret();
            richTextBox2.Update();   // main thread busy ho (Thread.Sleep) tab bhi line turant dikhe
        }

        // Kisi bhi thread se call kar sakte ho.
        public void AppendActivity(string message, ActivityLevel level = ActivityLevel.Info)
        {
            if (richTextBox2 == null || richTextBox2.IsDisposed) return;

            if (richTextBox2.InvokeRequired)
            {
                try { richTextBox2.BeginInvoke(new MethodInvoker(delegate { AppendActivity(message, level); })); }
                catch (Exception) { /* form band ho raha ho to ignore */ }
                return;
            }

            bool ro = richTextBox2.ReadOnly;
            try
            {
                richTextBox2.ReadOnly = false;
                _actLiveStart = -1;   // pichhli live line jaisi hai waisi final ho jaati hai

                richTextBox2.SelectionStart = richTextBox2.TextLength;
                richTextBox2.SelectionLength = 0;
                richTextBox2.SelectionColor = ActivityColor(level);
                richTextBox2.AppendText(ActivityStamp() + message + "\n");
                richTextBox2.SelectionColor = richTextBox2.ForeColor;

                int extra = richTextBox2.Lines.Length - ActivityMaxLines;
                if (extra > 0)
                {
                    int removed = richTextBox2.GetFirstCharIndexFromLine(extra);
                    richTextBox2.Select(0, removed);
                    richTextBox2.SelectedText = "";
                    ActivityShiftKeys(-1, -removed);
                }

                ActivityScrollEnd();
            }
            catch (Exception)
            {
                // log ki wajah se kabhi download nahi rukna chahiye
            }
            finally
            {
                try { richTextBox2.ReadOnly = ro; } catch (Exception) { }
            }
        }

        // Keyed lines ki positions badalni ho (kisi line ki lambai badli ya upar se lines hati)
        private void ActivityShiftKeys(int afterStart, int delta)
        {
            List<string> drop = new List<string>();
            foreach (string k in new List<string>(_actKeyStart.Keys))
            {
                if (_actKeyStart[k] > afterStart)
                {
                    _actKeyStart[k] += delta;
                    if (_actKeyStart[k] < 0) drop.Add(k);
                }
            }
            foreach (string k in drop) { _actKeyStart.Remove(k); _actKeyLen.Remove(k); _actKeyStamp.Remove(k); }
        }

        // Ek naam (key) ki sirf ek line: pehli baar aati hai to neeche judti hai, uske baad wahin badalti rehti hai.
        // (time wahi rehta hai jab wo pehli baar dikhi thi)
        public void AppendActivityKeyed(string key, string message, ActivityLevel level)
        {
            if (richTextBox2 == null || richTextBox2.IsDisposed) return;

            if (richTextBox2.InvokeRequired)
            {
                try { richTextBox2.BeginInvoke(new MethodInvoker(delegate { AppendActivityKeyed(key, message, level); })); }
                catch (Exception) { }
                return;
            }

            bool ro = richTextBox2.ReadOnly;
            try
            {
                richTextBox2.ReadOnly = false;
                Color col = ActivityColor(level);

                int start;
                if (_actKeyStart.TryGetValue(key, out start) && start + _actKeyLen[key] <= richTextBox2.TextLength)
                {
                    string text = _actKeyStamp[key] + message;
                    int oldLen = _actKeyLen[key];

                    richTextBox2.Select(start, oldLen);
                    richTextBox2.SelectedText = text;
                    richTextBox2.Select(start, text.Length);
                    richTextBox2.SelectionColor = col;

                    _actKeyLen[key] = text.Length;
                    if (text.Length != oldLen) ActivityShiftKeys(start, text.Length - oldLen);
                    if (_actLiveStart > start) _actLiveStart += text.Length - oldLen;
                }
                else
                {
                    _actLiveStart = -1;
                    string stamp = ActivityStamp();
                    string text = stamp + message;
                    start = richTextBox2.TextLength;

                    richTextBox2.SelectionStart = start;
                    richTextBox2.SelectionLength = 0;
                    richTextBox2.SelectionColor = col;
                    richTextBox2.AppendText(text + "\n");

                    _actKeyStart[key] = start;
                    _actKeyLen[key] = text.Length;
                    _actKeyStamp[key] = stamp;
                }

                richTextBox2.SelectionStart = richTextBox2.TextLength;
                richTextBox2.SelectionLength = 0;
                richTextBox2.SelectionColor = richTextBox2.ForeColor;
                ActivityScrollEnd();
            }
            catch (Exception)
            {
            }
            finally
            {
                try { richTextBox2.ReadOnly = ro; } catch (Exception) { }
            }
        }

        // Ek hi line jo baar-baar badalti hai (jaise "BlockLoad: 24.5 KB received..."), naye lines nahi banati.
        // finalize = true: ye line final ho jaati hai, agla message nayi line par aayega.
        public void AppendActivityLive(string message, ActivityLevel level = ActivityLevel.Progress, bool finalize = false)
        {
            if (richTextBox2 == null || richTextBox2.IsDisposed) return;

            if (richTextBox2.InvokeRequired)
            {
                try { richTextBox2.BeginInvoke(new MethodInvoker(delegate { AppendActivityLive(message, level, finalize); })); }
                catch (Exception) { }
                return;
            }

            bool ro = richTextBox2.ReadOnly;
            try
            {
                richTextBox2.ReadOnly = false;

                if (_actLiveStart >= 0 && _actLiveStart <= richTextBox2.TextLength)
                    richTextBox2.Select(_actLiveStart, richTextBox2.TextLength - _actLiveStart);
                else
                {
                    _actLiveStart = richTextBox2.TextLength;
                    richTextBox2.Select(_actLiveStart, 0);
                }

                richTextBox2.SelectionColor = ActivityColor(level);
                richTextBox2.SelectedText = ActivityStamp() + message + "\n";
                richTextBox2.SelectionColor = richTextBox2.ForeColor;

                if (finalize) _actLiveStart = -1;
                ActivityScrollEnd();
            }
            catch (Exception)
            {
            }
            finally
            {
                try { richTextBox2.ReadOnly = ro; } catch (Exception) { }
            }
        }

        public void ClearActivity()
        {
            if (richTextBox2 == null || richTextBox2.IsDisposed) return;
            if (richTextBox2.InvokeRequired)
            {
                try { richTextBox2.BeginInvoke(new MethodInvoker(ClearActivity)); }
                catch (Exception) { }
                return;
            }
            _actLiveStart = -1;
            _actKeyStart.Clear();
            _actKeyLen.Clear();
            _actKeyStamp.Clear();
            richTextBox2.Clear();
        }

        // chhote shortcuts (backend me likhne ke liye)
        public void ActInfo(string message)     { AppendActivity(message, ActivityLevel.Info); }
        public void ActOk(string message)       { AppendActivity(message, ActivityLevel.Success); }
        public void ActWarn(string message)     { AppendActivity(message, ActivityLevel.Warning); }
        public void ActProgress(string message) { AppendActivity(message, ActivityLevel.Progress); }

        // Error: log me red line + label11 par "Failed - ..." (progress wahi ruk jaata hai, 100% nahi hota)
        public void ActErr(string message)
        {
            AppendActivity(message, ActivityLevel.Error);
            ProgFail(message);
        }
    }
}

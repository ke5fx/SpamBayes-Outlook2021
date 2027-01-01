using System;
using System.Collections.Generic;
using System.Drawing;
using System.Runtime.InteropServices;
using System.Threading.Tasks;
using System.Windows.Forms;

namespace SpamBayes
{
    internal sealed class DialogOwner : IWin32Window
    {
        [ComImport, Guid("00000114-0000-0000-C000-000000000046"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
        private interface IOleWindow { [PreserveSig] int GetWindow(out IntPtr handle); }
        [DllImport("user32.dll")] private static extern IntPtr GetActiveWindow();

        public IntPtr Handle { get; private set; }
        public static IWin32Window For(object explorer)
        {
            IntPtr window = IntPtr.Zero;
            var owner = explorer as IOleWindow;
            if (owner != null && owner.GetWindow(out window) < 0) window = IntPtr.Zero;
            if (window == IntPtr.Zero) window = GetActiveWindow();
            return window == IntPtr.Zero ? null : new DialogOwner { Handle = window };
        }
    }

    internal sealed class SettingsDialog : Form
    {
        public readonly Settings Value;
        private readonly Func<FolderRef> pickFolder;

        public SettingsDialog(Settings settings, string status, string fieldWarning, Classifier model,
                              Func<FolderRef> pick, ActivityLog log, Action<Settings> save, Action recover,
                              Action retry = null)
        {
            SuspendLayout();
            Value = settings;
            pickFolder = pick;
            Text = "SpamBayes settings";
            Font = new Font("Segoe UI", 9);
            AutoScaleDimensions = new SizeF(96, 96);
            AutoScaleMode = AutoScaleMode.Dpi;
            FormBorderStyle = FormBorderStyle.FixedDialog;
            StartPosition = FormStartPosition.CenterParent;
            MaximizeBox = MinimizeBox = ShowInTaskbar = false;
            TextAt(model == null ? "Training unavailable" : string.Format("Active examples    {0:N0} good    {1:N0} spam        Labels only    {2:N0}",
                                 model.Good, model.Spam, model.LabelOnly), 18, 14, 530);
            TextAt("Keep the newest", 18, 45, 126);
            Limit(148, "Good mail limit", Value.GoodLimit, v => Value.GoodLimit = v);
            TextAt("good and", 260, 45, 74);
            Limit(338, "Spam limit", Value.SpamLimit, v => Value.SpamLimit = v);
            TextAt("spam", 450, 45, 80);
            TextAt(retry != null ? "Check access to training.sb, release any file lock, then click Retry access."
                 : model == null ? "See the status below. Close Outlook before restoring any backup."
                 : recover != null ? "Only verified training records are counted. See Recover training below."
                 : "Oldest training expires first. Labels stay. Retrain a message to use its words again.",
                   18, 74, 533);
            TextAt("Mail folders", 18, 105, 530).ForeColor = SystemColors.HotTrack;
            FolderRow("Monitor", 134, Value.Watch, f => Value.Watch = f, false);
            FolderRow("Spam", 170, Value.Spam, f => Value.Spam = f, true);
            FolderRow("Unsure", 206, Value.Unsure, f => Value.Unsure = f, true);
            TextAt("Spam or Unsure to Monitor trains good mail. Monitor or Unsure to Spam trains spam.",
                   18, 231, 535).ForeColor = SystemColors.GrayText;

            TextAt("Filtering", 18, 258, 80).ForeColor = SystemColors.HotTrack;
            if (model != null && recover == null)
                TextAt(string.Format("Scoring needs both classes. Moves need {0} active examples of each.",
                                     Classifier.MinimumForFiling), 100, 258, 453);
            CheckAt("Score new arrivals automatically", 288, Value.Automatic, v => Value.Automatic = v);
            CheckAt("Use Received routing clues", 288, Value.MineReceived, v => Value.MineReceived = v, 307);
            CheckAt("Move spam at or above", 322, Value.MoveSpam, v => Value.MoveSpam = v);
            CheckAt("Move unsure mail starting at", 358, Value.MoveUnsure, v => Value.MoveUnsure = v);
            Threshold(322, Value.SpamAt, v => Value.SpamAt = v);
            Threshold(358, Value.UnsureAt, v => Value.UnsureAt = v);
            if (model == null || recover != null)
                foreach (Control control in Controls)
                    if (control is Button || control is CheckBox || control is NumericUpDown) control.Enabled = false;
            TextAt("Auto-move only unread mail up to 72 hours old. Filter Now has no age or read limit.", 18, 393, 535);
            var state = TextAt(status, 18, 420, 535);
            state.Height = 38;
            state.ForeColor = SystemColors.GrayText;
            int warningHeight = 0;
            if (fieldWarning != null)
            {
                var warning = TextAt(fieldWarning, 18, 460, 535);
                warning.Height = Math.Max(40, warning.GetPreferredSize(new Size(warning.Width, 0)).Height);
                warningHeight = warning.Height + 4;
                warning.ForeColor = Color.DarkRed;
            }
            int buttonY = 474 + warningHeight;
            ClientSize = new Size(570, buttonY + 46);
            ButtonAt("Activity log...", 18, buttonY, 125).Click += delegate
            {
                try { using (var viewer = new ActivityDialog(log)) viewer.ShowDialog(this); }
                catch (Exception ex) { AddIn.Error("Cannot open the activity log.", ex); }
            };
            var ok = ButtonAt("Save", 345, buttonY, 95);
            ok.Enabled = model != null && recover == null;
            if (retry != null)
            {
                ButtonAt("Retry access", 150, buttonY, 165).Click += delegate
                {
                    try { retry(); DialogResult = DialogResult.Retry; }
                    catch (Exception ex) { AddIn.Error("Could not resume training. Restart Outlook.", ex); }
                };
            }
            else if (recover != null)
            {
                ButtonAt("Recover training...", 150, buttonY, 165).Click += delegate
                {
                    if (MessageBox.Show(this, "Back up the entire training file and use only the complete, verified records? " +
                        "The incomplete tail will remain in the backup. This refreshes training.sb.lastgood.",
                        "Recover training", MessageBoxButtons.YesNo, MessageBoxIcon.Question,
                        MessageBoxDefaultButton.Button2) != DialogResult.Yes) return;
                    try { recover(); DialogResult = DialogResult.OK; }
                    catch (Exception ex) { AddIn.Error("Recovery failed. Retry after clearing any file lock. Close Outlook before restoring a backup.", ex); }
                };
            }
            ok.Click += delegate
            {
                try { save(Value); DialogResult = DialogResult.OK; }
                catch (Exception ex) { AddIn.Error("Check your settings.", ex); }
            };
            var cancel = ButtonAt("Cancel", 450, buttonY, 95);
            cancel.DialogResult = DialogResult.Cancel;
            AcceptButton = ok;
            CancelButton = cancel;
            ResumeLayout(true);
        }

        private Label TextAt(string text, int x, int y, int width)
        {
            var label = new Label { Text = text, AutoEllipsis = true, UseMnemonic = false };
            label.SetBounds(x, y, width, 23);
            Controls.Add(label);
            return label;
        }

        private Button ButtonAt(string caption, int x, int y, int width)
        {
            var button = new Button { Text = caption };
            button.SetBounds(x, y, width, 28);
            Controls.Add(button);
            return button;
        }

        private void FolderRow(string label, int y, FolderRef current, Action<FolderRef> set, bool optional)
        {
            TextAt(label, 18, y + 4, 80);
            var box = new TextBox { ReadOnly = true, Text = current == null ? "" : current.Path, AccessibleName = label };
            box.SetBounds(104, y, 288, 24);
            Controls.Add(box);
            ButtonAt("Choose...", 399, y - 2, 80).Click += delegate
            {
                try
                {
                    var folder = pickFolder();
                    if (folder != null) { set(folder); box.Text = folder.Path; }
                }
                catch (Exception ex) { AddIn.Error("Cannot select that folder.", ex); }
            };
            if (optional)
                ButtonAt("Clear", 485, y - 2, 60).Click += delegate { set(null); box.Clear(); };
        }

        private void CheckAt(string label, int y, bool current, Action<bool> set, int x = 20)
        {
            var check = new CheckBox { Text = label, Checked = current };
            check.SetBounds(x, y, Math.Min(285, 550 - x), 24);
            check.CheckedChanged += delegate { set(check.Checked); };
            Controls.Add(check);
        }

        private void Limit(int x, string name, int current, Action<int> set)
        {
            var field = new NumericUpDown { Minimum = 1, Maximum = int.MaxValue,
                ThousandsSeparator = true, Value = current, AccessibleName = name };
            field.SetBounds(x, 41, 105, 24);
            field.ValueChanged += delegate { set((int)field.Value); };
            Controls.Add(field);
        }

        private void Threshold(int y, int current, Action<int> set)
        {
            var field = new NumericUpDown { Minimum = 1, Maximum = 100, Value = current };
            field.SetBounds(307, y, 66, 24);
            field.ValueChanged += delegate { set((int)field.Value); };
            Controls.Add(field);
            TextAt("%", 380, y + 3, 30);
        }
    }

    internal sealed class ActivityDialog : Form
    {
        private readonly ListView list = new ListView { Dock = DockStyle.Fill, View = View.Details,
            FullRowSelect = true, MultiSelect = false, HideSelection = false, VirtualMode = true };
        private readonly TextBox search = new TextBox { Width = 320, AccessibleName = "Search activity" };
        private readonly TextBox detail = new TextBox { ReadOnly = true, Multiline = true,
            Height = 145, Dock = DockStyle.Bottom, ScrollBars = ScrollBars.Vertical };
        private readonly Label status = new Label { AutoSize = true, Padding = new Padding(6, 6, 0, 0) };
        private List<string[]> rows = new List<string[]>();
        private readonly List<string[]> matches = new List<string[]>();

        public ActivityDialog(ActivityLog log)
        {
            Text = "SpamBayes activity";
            Font = new Font("Segoe UI", 9);
            StartPosition = FormStartPosition.CenterParent;
            ClientSize = new Size(1050, 600);
            MinimumSize = new Size(720, 400);
            var bar = new FlowLayoutPanel { Dock = DockStyle.Top, AutoSize = true, Padding = new Padding(6) };
            var month = new ComboBox { DropDownStyle = ComboBoxStyle.DropDownList, AccessibleName = "Month" };
            month.Items.AddRange(log.Months());
            bar.Controls.Add(month);
            bar.Controls.Add(new Label { Text = "Search", AutoSize = true, Padding = new Padding(6, 6, 0, 0) });
            bar.Controls.Add(search);
            bar.Controls.Add(status);
            int[] widths = { 190, 105, 190, 85, 190, 300, 200, 200, 200, 240, 200, 200 };
            for (int i = 0; i < widths.Length; ++i) list.Columns.Add(ActivityLog.Columns[i], widths[i]);
            list.RetrieveVirtualItem += (s, e) => e.Item = new ListViewItem(matches[e.ItemIndex]);
            list.SelectedIndexChanged += delegate
            {
                if (list.SelectedIndices.Count == 0) { detail.Clear(); return; }
                string[] row = matches[list.SelectedIndices[0]];
                var lines = new List<string>();
                for (int i = 0; i < row.Length; ++i)
                    if (!string.IsNullOrEmpty(row[i])) lines.Add(ActivityLog.Columns[i] + "    " + row[i]);
                detail.Lines = lines.ToArray();
            };
            Controls.Add(list);
            Controls.Add(detail);
            Controls.Add(bar);
            search.TextChanged += delegate { Filter(); };
            month.SelectedIndexChanged += async delegate
            {
                string selected = (string)month.SelectedItem;
                month.Enabled = search.Enabled = false;
                rows.Clear();
                Filter();
                status.Text = "Reading activity...";
                try
                {
                    var data = await Task.Run(() => log.Read(selected));
                    if (IsDisposed) return;
                    rows = data;
                    Filter();
                }
                catch (Exception ex)
                {
                    if (!IsDisposed) AddIn.Error("Cannot read this month.", ex);
                }
                finally { if (!IsDisposed) month.Enabled = search.Enabled = true; }
            };
            Shown += delegate
            {
                if (month.Items.Count > 0) month.SelectedIndex = 0;
                else status.Text = "No activity recorded yet.";
            };
        }

        private void Filter()
        {
            list.SelectedIndices.Clear();
            list.VirtualListSize = 0;
            detail.Clear();
            matches.Clear();
            string term = search.Text.Trim();
            foreach (string[] row in rows)
                if (term.Length == 0 || Array.Exists(row, value => value != null &&
                    value.IndexOf(term, StringComparison.OrdinalIgnoreCase) >= 0)) matches.Add(row);
            list.VirtualListSize = matches.Count;
            status.Text = matches.Count.ToString("N0") + " of " + rows.Count.ToString("N0") + " records";
        }
    }

    internal static class CluesDialog
    {
        public static void ShowScore(Score score, Settings settings, bool? label, bool active, IWin32Window owner)
        {
            using (var view = new Form())
            {
                view.Text = "SpamBayes clues";
                view.Font = new Font("Segoe UI", 9);
                view.StartPosition = FormStartPosition.CenterParent;
                view.MinimizeBox = view.ShowInTaskbar = false;
                view.ClientSize = new Size(610, 430);
                view.MinimumSize = new Size(540, 300);
                string training = label.HasValue ? (label.Value ? "Trained as spam" : "Trained as good") : "Untrained";
                if (label.HasValue && !active) training = label.Value ? "Spam (label only)" : "Good (label only)";
                var summary = new Label { Dock = DockStyle.Top, Padding = new Padding(12), Height = 54,
                    Text = string.Format("{0}    |    Spam score {1:P2}    |    {2} clues    |    {3}",
                        score.Classify(settings.UnsureAt, settings.SpamAt), score.Probability, score.Clues.Length, training) };
                var list = new ListView { Dock = DockStyle.Fill, View = View.Details, FullRowSelect = true,
                                          HeaderStyle = ColumnHeaderStyle.Nonclickable };
                list.Columns.Add("Clue (strongest first)", 310);
                list.Columns.Add("Spam probability", 120);
                list.Columns.Add("Good", 70);
                list.Columns.Add("Spam", 70);
                foreach (var c in score.Clues)
                    list.Items.Add(new ListViewItem(new[] { c.Token, c.Probability.ToString("P2"),
                                                             c.Good.ToString(), c.Spam.ToString() }));
                if (score.Clues.Length == 0) list.Items.Add("No distinguishing clues. Train more examples.");
                var close = new Button { Dock = DockStyle.Bottom, Text = "Close", Height = 33, DialogResult = DialogResult.OK };
                view.Controls.Add(list);
                view.Controls.Add(summary);
                view.Controls.Add(close);
                view.AcceptButton = view.CancelButton = close;
                view.ShowDialog(owner);
            }
        }
    }
}

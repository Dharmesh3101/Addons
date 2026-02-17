using ClosedXML.Excel;
using System;
using System.Data;
using System.Drawing;
using System.IO;
using System.Linq;
using System.Collections.Generic;
using System.Windows.Forms;
using System.Runtime.InteropServices;
using System.ComponentModel;
using Microsoft.Win32;

#nullable disable

namespace FileComparisonTool
{
    public partial class Form1 : Form
    {
        string[] baseFilePaths = Array.Empty<string>();
        string[] newFilePaths = Array.Empty<string>();

        readonly string desktopAddonsRoot = Path.Combine(
            Environment.GetFolderPath(Environment.SpecialFolder.Desktop), "Addons");

        readonly string appBasePath;

        Label lblBaseFile;
        Label lblNewFile;
        Label lblStatus;
        CheckBox chkFilter1;
        CheckBox chkFilter2;
        CheckBox chkFilter3;
        Button btnCompareDownload;
        ProgressBar progressBar;

        readonly int MAX_ROW_LIMIT = 10000;
        readonly int KEEP_DAYS = 30;

        BackgroundWorker bgWorker;

        readonly string[] keyFields = {
            "Pat #", "Pat F Name", "Pat L Name",
            "Pat Birthdate", "Date", "Appt Type",
            "Primary Ins Subscriber No"
        };

        readonly string[] specificColumns = {
            "Pat #", "Pat F Name", "Pat L Name",
            "Pat Birthdate", "Date", "Appt Type",
            "Reason", "ProviderName",
            "Primary Insurance Name",
            "Primary Ins Subscriber No"
        };

        readonly XLColor[] groupColors = new XLColor[]
        {
            XLColor.Yellow,
            XLColor.LightGreen,
            XLColor.LightSkyBlue,
            XLColor.LightSalmon,
            XLColor.Lavender,
            XLColor.PeachPuff,
            XLColor.LightPink,
            XLColor.Aquamarine,
            XLColor.Khaki,
            XLColor.LightCoral,
            XLColor.PaleTurquoise,
            XLColor.Thistle,
            XLColor.LightGoldenrodYellow,
            XLColor.MistyRose,
            XLColor.PaleGreen,
            XLColor.LightCyan,
            XLColor.Wheat,
            XLColor.Plum,
            XLColor.LightSteelBlue,
            XLColor.Bisque
        };

        private bool filter1Checked;
        private bool filter2Checked;
        private bool filter3Checked;

        public Form1()
        {
            InitializeComponent();
            appBasePath = GetReliableAppBasePath();
            BuildUI();
            SetupBackgroundWorker();
            Directory.CreateDirectory(desktopAddonsRoot);
            UpdateDesktopShortcutIcon();
            RegisterStartupIconUpdater();
        }

        private void RegisterStartupIconUpdater()
        {
            try
            {
                string exePath = System.Diagnostics.Process
                    .GetCurrentProcess().MainModule?.FileName;
                if (string.IsNullOrEmpty(exePath)) return;
                using RegistryKey key = Registry.CurrentUser.OpenSubKey(
                    @"SOFTWARE\Microsoft\Windows\CurrentVersion\Run", true);
                if (key == null) return;
                string currentValue = key.GetValue("AddonsIconUpdater")?.ToString() ?? "";
                string newValue = $"\"{exePath}\" --icononly";
                if (currentValue != newValue)
                    key.SetValue("AddonsIconUpdater", newValue);
            }
            catch { }
        }

        public static bool HandleIconOnlyMode(string[] args)
        {
            if (args == null || args.Length == 0) return false;
            bool isIconOnly = false;
            foreach (string arg in args)
            {
                if (arg.Equals("--icononly", StringComparison.OrdinalIgnoreCase))
                { isIconOnly = true; break; }
            }
            if (!isIconOnly) return false;
            try
            {
                string exePath = System.Diagnostics.Process
                    .GetCurrentProcess().MainModule?.FileName;
                if (string.IsNullOrEmpty(exePath)) return true;
                string appBase = Path.GetDirectoryName(exePath);
                int today = DateTime.Now.Day;
                string markerPath = Path.Combine(appBase, ".last_icon_day");
                if (File.Exists(markerPath))
                {
                    string stored = File.ReadAllText(markerPath).Trim();
                    if (stored == today.ToString()) return true;
                }
                string iconPath = Path.Combine(appBase, "icons", $"{today}.ico");
                if (!File.Exists(iconPath))
                {
                    iconPath = Path.Combine(appBase, "favicon.ico");
                    if (!File.Exists(iconPath)) return true;
                }
                string desktopPath = Environment.GetFolderPath(Environment.SpecialFolder.Desktop);
                string shortcutPath = null;
                string[] knownNames = { "Addons v 2.0.lnk", "Addons v2.0.lnk",
                    "Addons.lnk", "Converter.lnk", "FileComparisonTool.lnk" };
                foreach (string name in knownNames)
                {
                    string p = Path.Combine(desktopPath, name);
                    if (File.Exists(p)) { shortcutPath = p; break; }
                }
                if (shortcutPath == null)
                {
                    string ourExeName = Path.GetFileNameWithoutExtension(exePath).ToLowerInvariant();
                    foreach (string lnk in Directory.GetFiles(desktopPath, "*.lnk"))
                    {
                        try
                        {
                            Type st = Type.GetTypeFromProgID("WScript.Shell");
                            if (st == null) continue;
                            dynamic sh = Activator.CreateInstance(st);
                            dynamic sc = sh.CreateShortcut(lnk);
                            string target = sc.TargetPath?.ToString() ?? "";
                            Marshal.ReleaseComObject(sc);
                            Marshal.ReleaseComObject(sh);
                            if (target.ToLowerInvariant().Contains(ourExeName))
                            { shortcutPath = lnk; break; }
                        }
                        catch { }
                    }
                }
                if (shortcutPath == null) return true;
                Type shellType = Type.GetTypeFromProgID("WScript.Shell");
                if (shellType == null) return true;
                dynamic shell = Activator.CreateInstance(shellType);
                dynamic shortcut = shell.CreateShortcut(shortcutPath);
                string currentIcon = shortcut.IconLocation?.ToString() ?? "";
                string newIconLocation = iconPath + ",0";
                if (currentIcon != newIconLocation)
                {
                    shortcut.IconLocation = newIconLocation;
                    shortcut.Save();
                    NativeMethods.SHChangeNotify(0x00002000, 0x0005,
                        Marshal.StringToHGlobalUni(shortcutPath), IntPtr.Zero);
                    NativeMethods.SHChangeNotify(0x08000000, 0x0000,
                        IntPtr.Zero, IntPtr.Zero);
                    File.SetLastWriteTimeUtc(shortcutPath, DateTime.UtcNow);
                }
                Marshal.ReleaseComObject(shortcut);
                Marshal.ReleaseComObject(shell);
                try { File.WriteAllText(markerPath, today.ToString()); } catch { }
            }
            catch { }
            return true;
        }

        private void SetupBackgroundWorker()
        {
            bgWorker = new BackgroundWorker();
            bgWorker.WorkerReportsProgress = true;
            bgWorker.WorkerSupportsCancellation = false;
            bgWorker.DoWork += BgWorker_DoWork;
            bgWorker.ProgressChanged += BgWorker_ProgressChanged;
            bgWorker.RunWorkerCompleted += BgWorker_RunWorkerCompleted;
        }

        private string GetReliableAppBasePath()
        {
            string exePath = System.Diagnostics.Process
                .GetCurrentProcess().MainModule?.FileName;

            if (!string.IsNullOrEmpty(exePath))
            {
                string exeDir = Path.GetDirectoryName(exePath);
                if (Directory.Exists(Path.Combine(exeDir, "icons")))
                    return exeDir;
            }

            string[] candidates = {
                AppContext.BaseDirectory.TrimEnd(Path.DirectorySeparatorChar),
                Application.StartupPath,
                Environment.CurrentDirectory
            };

            foreach (string dir in candidates)
            {
                if (Directory.Exists(Path.Combine(dir, "icons")))
                    return dir;
            }

            return Path.GetDirectoryName(exePath)
                ?? AppContext.BaseDirectory.TrimEnd(Path.DirectorySeparatorChar);
        }

        private string GetTodayIconPath()
        {
            int today = DateTime.Now.Day;

            string iconPath = Path.Combine(appBasePath, "icons", $"{today}.ico");
            if (File.Exists(iconPath))
                return iconPath;

            iconPath = Path.Combine(appBasePath, "favicon.ico");
            if (File.Exists(iconPath))
                return iconPath;

            return null;
        }

        private void UpdateDesktopShortcutIcon()
        {
            try
            {
                int today = DateTime.Now.Day;

                string markerPath = Path.Combine(appBasePath, ".last_icon_day");
                if (File.Exists(markerPath))
                {
                    string stored = File.ReadAllText(markerPath).Trim();
                    if (stored == today.ToString())
                        return;
                }

                string iconPath = GetTodayIconPath();
                if (string.IsNullOrEmpty(iconPath))
                    return;

                string shortcutPath = FindDesktopShortcut();
                if (string.IsNullOrEmpty(shortcutPath))
                    return;

                Type shellType = Type.GetTypeFromProgID("WScript.Shell");
                if (shellType == null) return;

                dynamic shell = Activator.CreateInstance(shellType);
                dynamic shortcut = shell.CreateShortcut(shortcutPath);

                string currentIcon = shortcut.IconLocation?.ToString() ?? "";
                string newIconLocation = iconPath + ",0";

                if (currentIcon != newIconLocation)
                {
                    shortcut.IconLocation = newIconLocation;
                    shortcut.Save();
                    ForceIconRefresh(shortcutPath);
                }

                Marshal.ReleaseComObject(shortcut);
                Marshal.ReleaseComObject(shell);

                try { File.WriteAllText(markerPath, today.ToString()); }
                catch { }
            }
            catch { }
        }

        private string FindDesktopShortcut()
        {
            string desktopPath = Environment.GetFolderPath(
                Environment.SpecialFolder.Desktop);

            string[] knownNames = {
                "Addons v 2.0.lnk",
                "Addons v2.0.lnk",
                "Addons.lnk",
                "Converter.lnk",
                "FileComparisonTool.lnk"
            };

            foreach (string name in knownNames)
            {
                string path = Path.Combine(desktopPath, name);
                if (File.Exists(path))
                    return path;
            }

            string ourExePath = System.Diagnostics.Process
                .GetCurrentProcess().MainModule?.FileName ?? "";
            string ourExeName = Path.GetFileNameWithoutExtension(ourExePath)
                .ToLowerInvariant();

            string[] desktopPaths = {
                desktopPath,
                Environment.GetFolderPath(
                    Environment.SpecialFolder.CommonDesktopDirectory)
            };

            foreach (string desktop in desktopPaths)
            {
                if (!Directory.Exists(desktop)) continue;

                foreach (string lnk in Directory.GetFiles(desktop, "*.lnk"))
                {
                    try
                    {
                        string target = GetShortcutTarget(lnk);
                        if (!string.IsNullOrEmpty(target) &&
                            target.ToLowerInvariant().Contains(ourExeName))
                        {
                            return lnk;
                        }
                    }
                    catch { }
                }
            }

            return null;
        }

        private string GetShortcutTarget(string lnkPath)
        {
            Type shellType = Type.GetTypeFromProgID("WScript.Shell");
            if (shellType == null) return null;

            dynamic shell = Activator.CreateInstance(shellType);
            dynamic sc = shell.CreateShortcut(lnkPath);
            string target = sc.TargetPath?.ToString() ?? "";

            Marshal.ReleaseComObject(sc);
            Marshal.ReleaseComObject(shell);

            return target;
        }

        private void ForceIconRefresh(string shortcutPath)
        {
            try
            {
                NativeMethods.SHChangeNotify(
                    0x00002000, 0x0005,
                    Marshal.StringToHGlobalUni(shortcutPath),
                    IntPtr.Zero);

                NativeMethods.SHChangeNotify(
                    0x08000000, 0x0000,
                    IntPtr.Zero, IntPtr.Zero);

                File.SetLastWriteTimeUtc(shortcutPath, DateTime.UtcNow);
                DeleteIconCacheFiles();
            }
            catch { }
        }

        private void DeleteIconCacheFiles()
        {
            try
            {
                string localAppData = Environment.GetFolderPath(
                    Environment.SpecialFolder.LocalApplicationData);

                string cacheDir = Path.Combine(localAppData,
                    "Microsoft", "Windows", "Explorer");

                if (!Directory.Exists(cacheDir)) return;

                foreach (string file in Directory.GetFiles(
                    cacheDir, "iconcache_*.db"))
                {
                    try { File.Delete(file); }
                    catch { }
                }

                foreach (string file in Directory.GetFiles(
                    cacheDir, "thumbcache_*.db"))
                {
                    try { File.Delete(file); }
                    catch { }
                }
            }
            catch { }
        }

        private void BuildUI()
        {
            string iconPath = GetTodayIconPath();
            if (!string.IsNullOrEmpty(iconPath))
            {
                try { this.Icon = new System.Drawing.Icon(iconPath); }
                catch { }
            }

            this.Text = "Addons v2.0";
            this.Size = new Size(420, 620);
            this.FormBorderStyle = FormBorderStyle.FixedSingle;
            this.MaximizeBox = false;
            this.StartPosition = FormStartPosition.CenterScreen;
            this.BackColor = Color.WhiteSmoke;

            int left = 20, width = 360, height = 35, top = 15;

            GroupBox grpFiles = new GroupBox
            {
                Text = "File Selection",
                Location = new Point(left - 5, top),
                Size = new Size(width + 20, 200),
                Font = new Font("Segoe UI", 10, FontStyle.Bold)
            };
            this.Controls.Add(grpFiles);

            Button btnSelectBase = new Button
            {
                Text = "Select Base File(s)",
                Location = new Point(15, 30),
                Size = new Size(width - 10, height),
                Font = new Font("Segoe UI", 9, FontStyle.Regular),
                BackColor = Color.SteelBlue,
                ForeColor = Color.White,
                FlatStyle = FlatStyle.Flat,
                Cursor = Cursors.Hand
            };
            btnSelectBase.FlatAppearance.BorderSize = 0;
            btnSelectBase.Click += SelectBaseFile;
            grpFiles.Controls.Add(btnSelectBase);

            lblBaseFile = new Label
            {
                Text = "No file selected",
                Location = new Point(15, 72),
                Size = new Size(width - 10, 25),
                BackColor = Color.LightGray,
                Font = new Font("Segoe UI", 9),
                AutoEllipsis = true,
                TextAlign = ContentAlignment.MiddleLeft,
                Padding = new Padding(5, 0, 0, 0)
            };
            grpFiles.Controls.Add(lblBaseFile);

            Button btnSelectNew = new Button
            {
                Text = "Select New File(s)",
                Location = new Point(15, 110),
                Size = new Size(width - 10, height),
                Font = new Font("Segoe UI", 9, FontStyle.Regular),
                BackColor = Color.MediumSeaGreen,
                ForeColor = Color.White,
                FlatStyle = FlatStyle.Flat,
                Cursor = Cursors.Hand
            };
            btnSelectNew.FlatAppearance.BorderSize = 0;
            btnSelectNew.Click += SelectNewFile;
            grpFiles.Controls.Add(btnSelectNew);

            lblNewFile = new Label
            {
                Text = "No file selected",
                Location = new Point(15, 152),
                Size = new Size(width - 10, 25),
                BackColor = Color.LightBlue,
                Font = new Font("Segoe UI", 9),
                AutoEllipsis = true,
                TextAlign = ContentAlignment.MiddleLeft,
                Padding = new Padding(5, 0, 0, 0)
            };
            grpFiles.Controls.Add(lblNewFile);

            top = grpFiles.Bottom + 15;

            GroupBox grpFilters = new GroupBox
            {
                Text = "Filters",
                Location = new Point(left - 5, top),
                Size = new Size(width + 20, 170),
                Font = new Font("Segoe UI", 10, FontStyle.Bold)
            };
            this.Controls.Add(grpFilters);

            chkFilter1 = new CheckBox
            {
                Text = "Filter 1: Addons Only (New Patients)",
                Location = new Point(15, 35),
                Size = new Size(width - 10, 30),
                Font = new Font("Segoe UI", 9, FontStyle.Regular),
                Checked = true
            };
            grpFilters.Controls.Add(chkFilter1);

            chkFilter2 = new CheckBox
            {
                Text = "Filter 2: Group & Highlight Duplicate Pat#",
                Location = new Point(15, 75),
                Size = new Size(width - 10, 30),
                Font = new Font("Segoe UI", 9, FontStyle.Regular)
            };
            grpFilters.Controls.Add(chkFilter2);

            chkFilter3 = new CheckBox
            {
                Text = "Filter 3: Specific Columns Only (10 fields)",
                Location = new Point(15, 115),
                Size = new Size(width - 10, 30),
                Font = new Font("Segoe UI", 9, FontStyle.Regular)
            };
            grpFilters.Controls.Add(chkFilter3);

            top = grpFilters.Bottom + 15;

            GroupBox grpActions = new GroupBox
            {
                Text = "Actions",
                Location = new Point(left - 5, top),
                Size = new Size(width + 20, 80),
                Font = new Font("Segoe UI", 10, FontStyle.Bold)
            };
            this.Controls.Add(grpActions);

            btnCompareDownload = new Button
            {
                Text = "Compare & Download",
                Location = new Point(15, 30),
                Size = new Size(width - 10, 40),
                Font = new Font("Segoe UI", 10, FontStyle.Bold),
                BackColor = Color.OrangeRed,
                ForeColor = Color.White,
                FlatStyle = FlatStyle.Flat,
                Cursor = Cursors.Hand
            };
            btnCompareDownload.FlatAppearance.BorderSize = 0;
            btnCompareDownload.Click += CompareAndDownload;
            grpActions.Controls.Add(btnCompareDownload);

            top = grpActions.Bottom + 10;

            progressBar = new ProgressBar
            {
                Location = new Point(left, top),
                Size = new Size(width, 20),
                Style = ProgressBarStyle.Continuous,
                Minimum = 0,
                Maximum = 100,
                Value = 0,
                Visible = false
            };
            this.Controls.Add(progressBar);

            top = progressBar.Bottom + 5;

            string iconStatus = GetTodayIconPath() != null
                ? $"✅ Day {DateTime.Now.Day}"
                : "❌ Not found";

            lblStatus = new Label
            {
                Text = $"Ready | Icon: {iconStatus}",
                Location = new Point(left, top),
                Size = new Size(width, 40),
                Font = new Font("Segoe UI", 8, FontStyle.Italic),
                ForeColor = Color.DarkGray,
                TextAlign = ContentAlignment.MiddleCenter,
                AutoEllipsis = true
            };
            this.Controls.Add(lblStatus);
        }

        private string GetTodayFolder()
        {
            string todayFolder = Path.Combine(
                desktopAddonsRoot, DateTime.Now.ToString("yyyy-MM-dd"));
            Directory.CreateDirectory(todayFolder);
            return todayFolder;
        }

        private void SelectBaseFile(object sender, EventArgs e)
        {
            using OpenFileDialog ofd = new OpenFileDialog
            {
                Title = "Select Base File(s)",
                Filter = "Excel and CSV Files|*.xlsx;*.csv",
                Multiselect = true
            };

            if (ofd.ShowDialog() == DialogResult.OK)
            {
                baseFilePaths = ofd.FileNames;
                lblBaseFile.Text = baseFilePaths.Length == 1
                    ? Path.GetFileName(baseFilePaths[0])
                    : $"{baseFilePaths.Length} files selected";
                UpdateStatus($"Base: {baseFilePaths.Length} file(s) loaded");
            }
        }

        private void SelectNewFile(object sender, EventArgs e)
        {
            using OpenFileDialog ofd = new OpenFileDialog
            {
                Title = "Select New File(s)",
                Filter = "Excel and CSV Files|*.xlsx;*.csv",
                Multiselect = true
            };

            if (ofd.ShowDialog() == DialogResult.OK)
            {
                newFilePaths = ofd.FileNames;
                lblNewFile.Text = newFilePaths.Length == 1
                    ? Path.GetFileName(newFilePaths[0])
                    : $"{newFilePaths.Length} files selected";
                UpdateStatus($"New: {newFilePaths.Length} file(s) loaded");
            }
        }

        private DataTable MergeFiles(string[] filePaths, string label)
        {
            if (filePaths.Length == 0)
                return new DataTable();

            DataTable merged = LoadFileAsDataTable(filePaths[0]);

            if (filePaths.Length == 1)
                return merged;

            string baseHeaders = string.Join(",",
                merged.Columns.Cast<DataColumn>().Select(c => c.ColumnName));

            for (int i = 1; i < filePaths.Length; i++)
            {
                DataTable next = LoadFileAsDataTable(filePaths[i]);

                string nextHeaders = string.Join(",",
                    next.Columns.Cast<DataColumn>().Select(c => c.ColumnName));

                if (baseHeaders != nextHeaders)
                {
                    throw new Exception(
                        $"Header mismatch in {label}!\n\n" +
                        $"File 1: {Path.GetFileName(filePaths[0])}\n" +
                        $"File {i + 1}: {Path.GetFileName(filePaths[i])}\n\n" +
                        $"All files must have identical headers.");
                }

                foreach (DataRow row in next.Rows)
                    merged.ImportRow(row);
            }

            return merged;
        }

        private DataTable CleanOldData(DataTable table, out int removedCount, out DateTime cutoffDate)
        {
            removedCount = 0;
            cutoffDate = DateTime.Now.AddDays(-KEEP_DAYS);

            if (table.Rows.Count < MAX_ROW_LIMIT)
                return table;

            if (!table.Columns.Contains("Date"))
                return table;

            DataTable cleaned = table.Clone();

            foreach (DataRow row in table.Rows)
            {
                string dateStr = row["Date"]?.ToString() ?? "";
                bool isOld = false;

                if (DateTime.TryParse(dateStr, out DateTime rowDate))
                {
                    if (rowDate < cutoffDate)
                        isOld = true;
                }

                string[] formats = {
                    "dd/MM/yyyy", "d/M/yyyy", "MM/dd/yyyy", "M/d/yyyy",
                    "yyyy-MM-dd", "dd-MM-yyyy", "d-M-yyyy",
                    "MM/dd/yyyy hh:mm:ss tt", "dd/MM/yyyy HH:mm:ss",
                    "M/d/yyyy h:mm:ss tt", "yyyy-MM-dd HH:mm:ss"
                };

                if (!isOld && DateTime.TryParseExact(dateStr, formats, null,
                    System.Globalization.DateTimeStyles.None, out DateTime rowDate2))
                {
                    if (rowDate2 < cutoffDate)
                        isOld = true;
                }

                if (isOld)
                    removedCount++;
                else
                    cleaned.ImportRow(row);
            }

            return cleaned;
        }

        private DataTable GetRemovedOldData(DataTable table)
        {
            DateTime cutoffDate = DateTime.Now.AddDays(-KEEP_DAYS);
            DataTable removed = table.Clone();

            if (table.Rows.Count < MAX_ROW_LIMIT)
                return removed;

            if (!table.Columns.Contains("Date"))
                return removed;

            foreach (DataRow row in table.Rows)
            {
                string dateStr = row["Date"]?.ToString() ?? "";
                bool isOld = false;

                if (DateTime.TryParse(dateStr, out DateTime rowDate))
                {
                    if (rowDate < cutoffDate)
                        isOld = true;
                }

                string[] formats = {
                    "dd/MM/yyyy", "d/M/yyyy", "MM/dd/yyyy", "M/d/yyyy",
                    "yyyy-MM-dd", "dd-MM-yyyy", "d-M-yyyy",
                    "MM/dd/yyyy hh:mm:ss tt", "dd/MM/yyyy HH:mm:ss",
                    "M/d/yyyy h:mm:ss tt", "yyyy-MM-dd HH:mm:ss"
                };

                if (!isOld && DateTime.TryParseExact(dateStr, formats, null,
                    System.Globalization.DateTimeStyles.None, out DateTime rowDate2))
                {
                    if (rowDate2 < cutoffDate)
                        isOld = true;
                }

                if (isOld)
                    removed.ImportRow(row);
            }

            return removed;
        }

        private void CompareAndDownload(object sender, EventArgs e)
        {
            if (baseFilePaths.Length == 0 || newFilePaths.Length == 0)
            {
                MessageBox.Show("Please select both Base and New files.",
                    "Missing Files", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            if (!chkFilter1.Checked && !chkFilter2.Checked && !chkFilter3.Checked)
            {
                MessageBox.Show("Please select at least one filter.",
                    "No Filter", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            if (bgWorker.IsBusy)
            {
                MessageBox.Show("Processing is already in progress.",
                    "Busy", MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }

            filter1Checked = chkFilter1.Checked;
            filter2Checked = chkFilter2.Checked;
            filter3Checked = chkFilter3.Checked;

            btnCompareDownload.Enabled = false;
            btnCompareDownload.Text = "Processing...";
            btnCompareDownload.BackColor = Color.Gray;
            progressBar.Visible = true;
            progressBar.Value = 0;
            this.Cursor = Cursors.WaitCursor;
            UpdateStatus("Processing started...");

            bgWorker.RunWorkerAsync();
        }

        private void BgWorker_DoWork(object sender, DoWorkEventArgs e)
        {
            bgWorker.ReportProgress(5, "Merging base files...");
            DataTable baseTable = MergeFiles(baseFilePaths, "Base Files");

            bgWorker.ReportProgress(15, "Merging new files...");
            DataTable newTable = MergeFiles(newFilePaths, "New Files");

            var missingBase = keyFields.Where(k => !baseTable.Columns.Contains(k)).ToList();
            var missingNew = keyFields.Where(k => !newTable.Columns.Contains(k)).ToList();

            if (missingBase.Count > 0)
            {
                e.Result = new WorkerResult
                {
                    Success = false,
                    ErrorMessage = $"Base File is missing required columns:\n\n" +
                        string.Join("\n", missingBase.Select(m => $"  - {m}"))
                };
                return;
            }

            if (missingNew.Count > 0)
            {
                e.Result = new WorkerResult
                {
                    Success = false,
                    ErrorMessage = $"New File is missing required columns:\n\n" +
                        string.Join("\n", missingNew.Select(m => $"  - {m}"))
                };
                return;
            }

            bgWorker.ReportProgress(25, "Cleaning old data from base...");
            int baseOriginalCount = baseTable.Rows.Count;
            int baseRemovedCount = 0;
            DateTime baseCutoffDate = DateTime.Now.AddDays(-KEEP_DAYS);
            DataTable baseRemovedData = GetRemovedOldData(baseTable);
            baseTable = CleanOldData(baseTable, out baseRemovedCount, out baseCutoffDate);

            bgWorker.ReportProgress(35, "Finding addons...");
            DataTable addons = GetAddons(baseTable, newTable);

            bgWorker.ReportProgress(45, "Finding base-only patients...");
            DataTable baseOnly = GetBaseOnlyPatients(baseTable, newTable);

            bgWorker.ReportProgress(50, "Finding skipped patients...");
            DataTable skippedPatients = GetSkippedPatients(baseTable, newTable);

            if (addons.Rows.Count == 0 && filter1Checked)
            {
                e.Result = new WorkerResult
                {
                    Success = false,
                    ErrorMessage = "No new add-on entries found.\n" +
                        "All patients in New File already exist in Base.",
                    IsNoAddons = true
                };
                return;
            }

            bgWorker.ReportProgress(55, "Applying filters...");
            DataTable resultTable = addons.Copy();
            List<string> duplicatePatNums = new List<string>();
            Dictionary<string, XLColor> patColorMap =
                new Dictionary<string, XLColor>();

            if (filter2Checked)
            {
                resultTable = GroupByPatNum(resultTable, out duplicatePatNums);
                patColorMap = BuildColorMap(duplicatePatNums);
            }

            if (filter3Checked)
                resultTable = FilterSpecificColumns(resultTable);

            bgWorker.ReportProgress(60, "Building final output...");
            DataTable finalOutput = baseTable.Copy();
            foreach (DataRow row in addons.Rows)
            {
                DataRow newRow = finalOutput.NewRow();
                foreach (DataColumn col in finalOutput.Columns)
                {
                    if (addons.Columns.Contains(col.ColumnName))
                        newRow[col.ColumnName] = row[col.ColumnName];
                }
                finalOutput.Rows.Add(newRow);
            }

            bgWorker.ReportProgress(65, "Cleaning old data from final output...");
            int finalOriginalCount = finalOutput.Rows.Count;
            int finalRemovedCount = 0;
            DateTime finalCutoffDate = DateTime.Now.AddDays(-KEEP_DAYS);
            DataTable finalRemovedData = GetRemovedOldData(finalOutput);
            finalOutput = CleanOldData(finalOutput, out finalRemovedCount, out finalCutoffDate);

            List<string> finalDuplicates = FindDuplicatePatNums(finalOutput);
            Dictionary<string, XLColor> finalColorMap = BuildColorMap(finalDuplicates);
            finalOutput = SortAndGroupTable(finalOutput, finalDuplicates);

            string todayFolder = GetTodayFolder();
            string timestamp = DateTime.Now.ToString("HH-mm-ss");

            string addonsPath = Path.Combine(todayFolder,
                $"Addons_{DateTime.Now:yyyy-MM-dd}_{timestamp}.xlsx");
            string finalPath = Path.Combine(todayFolder,
                $"FinalOutput_{DateTime.Now:yyyy-MM-dd}_{timestamp}.xlsx");
            string mergedBasePath = Path.Combine(todayFolder,
                $"MergedBase_{DateTime.Now:yyyy-MM-dd}_{timestamp}.xlsx");
            string mergedNewPath = Path.Combine(todayFolder,
                $"MergedNew_{DateTime.Now:yyyy-MM-dd}_{timestamp}.xlsx");

            bgWorker.ReportProgress(70, "Saving addons file...");
            if (filter2Checked)
                SaveWithHighlight(resultTable, addonsPath,
                    duplicatePatNums, patColorMap,
                    baseTable, newTable, baseOnly,
                    skippedPatients, addons,
                    0, 0, DateTime.Now, null, null);
            else
                SaveWithHighlight(resultTable, addonsPath,
                    new List<string>(),
                    new Dictionary<string, XLColor>(),
                    baseTable, newTable, baseOnly,
                    skippedPatients, addons,
                    0, 0, DateTime.Now, null, null);

            bgWorker.ReportProgress(80, "Saving final output file...");
            SaveWithHighlight(finalOutput, finalPath,
                finalDuplicates, finalColorMap,
                baseTable, newTable, baseOnly,
                skippedPatients, addons,
                baseRemovedCount + finalRemovedCount,
                baseOriginalCount + finalOriginalCount,
                finalCutoffDate,
                baseRemovedData, finalRemovedData);

            bgWorker.ReportProgress(90, "Saving merged files...");
            SaveDataTableToExcel(baseTable, mergedBasePath);
            SaveDataTableToExcel(newTable, mergedNewPath);

            bgWorker.ReportProgress(100, "Complete!");

            string mergeInfo = "";
            if (baseFilePaths.Length > 1)
                mergeInfo += $"Base files merged: {baseFilePaths.Length}\n";
            if (newFilePaths.Length > 1)
                mergeInfo += $"New files merged: {newFilePaths.Length}\n";

            string cleanupInfo = "";
            if (baseRemovedCount > 0 || finalRemovedCount > 0)
            {
                cleanupInfo =
                    $"\n⚠️ DATA CLEANUP APPLIED:\n" +
                    $"Base rows removed (older than {KEEP_DAYS} days): {baseRemovedCount}\n" +
                    $"Final rows removed (older than {KEEP_DAYS} days): {finalRemovedCount}\n" +
                    $"Cutoff date: {finalCutoffDate:MM/dd/yyyy}\n";
            }

            e.Result = new WorkerResult
            {
                Success = true,
                Message =
                    $"Files saved successfully!\n\n" +
                    mergeInfo +
                    $"Base Patients: {baseTable.Rows.Count}\n" +
                    $"New File Patients: {newTable.Rows.Count}\n" +
                    $"Addon Patients: {addons.Rows.Count}\n" +
                    $"Base Only Patients: {baseOnly.Rows.Count}\n" +
                    $"Skipped (in both): {skippedPatients.Rows.Count}\n" +
                    $"Final Output Total: {finalOutput.Rows.Count}\n" +
                    $"Duplicate Pat# in Addons: {duplicatePatNums.Count}\n" +
                    $"Duplicate Pat# in Final: {finalDuplicates.Count}\n" +
                    cleanupInfo +
                    $"\nSaved to:\n{todayFolder}\n\n" +
                    $"{Path.GetFileName(addonsPath)}\n" +
                    $"{Path.GetFileName(finalPath)}\n" +
                    $"{Path.GetFileName(mergedBasePath)}\n" +
                    $"{Path.GetFileName(mergedNewPath)}",
                TodayFolder = todayFolder
            };
        }

        private void BgWorker_ProgressChanged(object sender, ProgressChangedEventArgs e)
        {
            progressBar.Value = e.ProgressPercentage;
            if (e.UserState is string statusText)
                UpdateStatus($"{e.ProgressPercentage}% - {statusText}");
        }

        private void BgWorker_RunWorkerCompleted(object sender, RunWorkerCompletedEventArgs e)
        {
            btnCompareDownload.Enabled = true;
            btnCompareDownload.Text = "Compare & Download";
            btnCompareDownload.BackColor = Color.OrangeRed;
            progressBar.Visible = false;
            progressBar.Value = 0;
            this.Cursor = Cursors.Default;

            if (e.Error != null)
            {
                UpdateStatus("Error occurred.");
                MessageBox.Show($"Error: {e.Error.Message}", "Error",
                    MessageBoxButtons.OK, MessageBoxIcon.Error);
                return;
            }

            if (e.Result is WorkerResult result)
            {
                if (result.IsNoAddons)
                {
                    UpdateStatus("No addons found.");
                    MessageBox.Show(result.ErrorMessage,
                        "No Addons", MessageBoxButtons.OK,
                        MessageBoxIcon.Information);
                    return;
                }

                if (!result.Success)
                {
                    UpdateStatus("Validation failed.");
                    MessageBox.Show(result.ErrorMessage,
                        "Error", MessageBoxButtons.OK,
                        MessageBoxIcon.Error);
                    return;
                }

                UpdateStatus(
                    $"Done! Saved to Desktop/Addons/{DateTime.Now:yyyy-MM-dd}");
                MessageBox.Show(result.Message,
                    "Success", MessageBoxButtons.OK,
                    MessageBoxIcon.Information);
            }
        }

        private DataTable GetAddons(DataTable baseTable, DataTable newTable)
        {
            DataTable addons = newTable.Clone();

            var basePatNums = new HashSet<string>(
                baseTable.AsEnumerable().Select(r =>
                    r.Table.Columns.Contains("Pat #")
                        ? NormalizeValue(r["Pat #"])
                        : ""));

            var existingKeys = new HashSet<string>(
                baseTable.AsEnumerable().Select(r => BuildKey(r)));

            foreach (DataRow row in newTable.Rows)
            {
                string patNum = row.Table.Columns.Contains("Pat #")
                    ? NormalizeValue(row["Pat #"])
                    : "";

                if (!string.IsNullOrEmpty(patNum) && basePatNums.Contains(patNum))
                    continue;

                if (string.IsNullOrEmpty(patNum))
                {
                    if (!existingKeys.Contains(BuildKey(row)))
                        addons.ImportRow(row);
                }
                else
                {
                    addons.ImportRow(row);
                }
            }

            return addons;
        }

        private DataTable GetBaseOnlyPatients(DataTable baseTable, DataTable newTable)
        {
            DataTable baseOnly = baseTable.Clone();

            var newPatNums = new HashSet<string>(
                newTable.AsEnumerable().Select(r =>
                    r.Table.Columns.Contains("Pat #")
                        ? NormalizeValue(r["Pat #"])
                        : ""));

            foreach (DataRow row in baseTable.Rows)
            {
                string patNum = row.Table.Columns.Contains("Pat #")
                    ? NormalizeValue(row["Pat #"])
                    : "";

                if (!string.IsNullOrEmpty(patNum) && !newPatNums.Contains(patNum))
                    baseOnly.ImportRow(row);
                else if (string.IsNullOrEmpty(patNum))
                    baseOnly.ImportRow(row);
            }

            return baseOnly;
        }

        private DataTable GetSkippedPatients(DataTable baseTable, DataTable newTable)
        {
            DataTable skipped = newTable.Clone();

            var basePatNums = new HashSet<string>(
                baseTable.AsEnumerable().Select(r =>
                    r.Table.Columns.Contains("Pat #")
                        ? NormalizeValue(r["Pat #"])
                        : ""));

            foreach (DataRow row in newTable.Rows)
            {
                string patNum = row.Table.Columns.Contains("Pat #")
                    ? NormalizeValue(row["Pat #"])
                    : "";

                if (!string.IsNullOrEmpty(patNum) && basePatNums.Contains(patNum))
                    skipped.ImportRow(row);
            }

            return skipped;
        }

        private string BuildKey(DataRow row)
        {
            return string.Join("||",
                keyFields.Select(k =>
                    row.Table.Columns.Contains(k)
                        ? NormalizeValue(row[k])
                        : ""));
        }

        private string NormalizeValue(object val)
        {
            if (val == null || val == DBNull.Value)
                return "";

            string str = val.ToString().Trim();

            if (string.IsNullOrEmpty(str))
                return "";

            string strLower = str.ToLowerInvariant();

            string[] formats = {
                "dd/MM/yyyy", "d/M/yyyy", "MM/dd/yyyy", "M/d/yyyy",
                "yyyy-MM-dd", "dd-MM-yyyy", "d-M-yyyy",
                "MM/dd/yyyy hh:mm:ss tt", "dd/MM/yyyy HH:mm:ss",
                "M/d/yyyy h:mm:ss tt", "yyyy-MM-dd HH:mm:ss",
                "MM/dd/yyyy HH:mm:ss", "M/d/yyyy HH:mm:ss",
                "dd/MM/yyyy hh:mm:ss tt", "d/M/yyyy h:mm:ss tt",
                "yyyy-MM-ddTHH:mm:ss", "yyyy-MM-ddTHH:mm:ss.fff"
            };

            if (DateTime.TryParseExact(str, formats, null,
                System.Globalization.DateTimeStyles.None, out DateTime dt))
                return dt.ToString("yyyy-MM-dd");

            if (DateTime.TryParse(str, out DateTime dt2))
                return dt2.ToString("yyyy-MM-dd");

            return strLower;
        }

        private DataTable GroupByPatNum(DataTable table,
            out List<string> duplicatePatNums)
        {
            duplicatePatNums = new List<string>();

            if (!table.Columns.Contains("Pat #"))
                return table;

            var patGroups = table.AsEnumerable()
                .GroupBy(r => NormalizeValue(r["Pat #"]))
                .Where(g => !string.IsNullOrEmpty(g.Key))
                .OrderBy(g => g.Key)
                .ToList();

            foreach (var group in patGroups)
            {
                if (group.Count() > 1)
                    duplicatePatNums.Add(group.Key);
            }

            DataTable sorted = table.Clone();

            foreach (var group in patGroups.Where(g => g.Count() > 1))
                foreach (var row in group.OrderBy(r => r["Date"]?.ToString()))
                    sorted.ImportRow(row);

            foreach (var group in patGroups.Where(g => g.Count() == 1))
                foreach (var row in group)
                    sorted.ImportRow(row);

            return sorted;
        }

        private DataTable SortAndGroupTable(DataTable table,
            List<string> duplicatePatNums)
        {
            if (!table.Columns.Contains("Pat #") ||
                duplicatePatNums.Count == 0)
                return table;

            DataTable sorted = table.Clone();
            var allRows = table.AsEnumerable().ToList();

            foreach (var row in allRows.Where(r =>
                !duplicatePatNums.Contains(NormalizeValue(r["Pat #"]))))
                sorted.ImportRow(row);

            var groups = allRows
                .Where(r => duplicatePatNums.Contains(
                    NormalizeValue(r["Pat #"])))
                .GroupBy(r => NormalizeValue(r["Pat #"]))
                .OrderBy(g => g.Key);

            foreach (var group in groups)
                foreach (var row in group.OrderBy(r => r["Date"]?.ToString()))
                    sorted.ImportRow(row);

            return sorted;
        }

        private List<string> FindDuplicatePatNums(DataTable table)
        {
            if (!table.Columns.Contains("Pat #"))
                return new List<string>();

            return table.AsEnumerable()
                .GroupBy(r => NormalizeValue(r["Pat #"]))
                .Where(g => g.Count() > 1 && !string.IsNullOrEmpty(g.Key))
                .Select(g => g.Key)
                .ToList();
        }

        private Dictionary<string, XLColor> BuildColorMap(
            List<string> duplicatePatNums)
        {
            var map = new Dictionary<string, XLColor>();
            for (int i = 0; i < duplicatePatNums.Count; i++)
                map[duplicatePatNums[i]] = groupColors[i % groupColors.Length];
            return map;
        }

        private DataTable FilterSpecificColumns(DataTable table)
        {
            DataTable filtered = new DataTable();

            foreach (string col in specificColumns)
                if (table.Columns.Contains(col))
                    filtered.Columns.Add(col, typeof(string));

            foreach (DataRow row in table.Rows)
            {
                DataRow newRow = filtered.NewRow();
                foreach (DataColumn col in filtered.Columns)
                    if (table.Columns.Contains(col.ColumnName))
                        newRow[col.ColumnName] =
                            row[col.ColumnName]?.ToString() ?? "";
                filtered.Rows.Add(newRow);
            }

            return filtered;
        }

        private bool ValidateKeyColumns(DataTable table, string fileName)
        {
            var missing = keyFields
                .Where(k => !table.Columns.Contains(k)).ToList();

            if (missing.Count > 0)
            {
                MessageBox.Show(
                    $"{fileName} is missing required columns:\n\n" +
                    string.Join("\n", missing.Select(m => $"  - {m}")),
                    "Missing Columns", MessageBoxButtons.OK,
                    MessageBoxIcon.Error);
                return false;
            }

            return true;
        }

        private DataTable LoadFileAsDataTable(string filePath)
        {
            return filePath.EndsWith(".csv", StringComparison.OrdinalIgnoreCase)
                ? ReadCsvToTable(filePath)
                : LoadExcelAsDataTable(filePath);
        }

        private DataTable ReadCsvToTable(string path)
        {
            var dt = new DataTable();
            using var reader = new StreamReader(path);

            string headerLine = reader.ReadLine();
            if (string.IsNullOrEmpty(headerLine))
                return dt;

            var headers = ParseCsvLine(headerLine);
            foreach (var h in headers)
                dt.Columns.Add(h.Trim());

            while (!reader.EndOfStream)
            {
                string line = reader.ReadLine();
                if (string.IsNullOrEmpty(line)) continue;

                var values = ParseCsvLine(line);
                var row = dt.NewRow();

                for (int i = 0; i < Math.Min(values.Length,
                    dt.Columns.Count); i++)
                    row[i] = values[i].Trim();

                dt.Rows.Add(row);
            }

            return dt;
        }

        private string[] ParseCsvLine(string line)
        {
            var result = new List<string>();
            bool inQuotes = false;
            string current = "";

            for (int i = 0; i < line.Length; i++)
            {
                char c = line[i];

                if (c == '"')
                {
                    if (inQuotes && i + 1 < line.Length && line[i + 1] == '"')
                    {
                        current += '"';
                        i++;
                    }
                    else
                    {
                        inQuotes = !inQuotes;
                    }
                }
                else if (c == ',' && !inQuotes)
                {
                    result.Add(current);
                    current = "";
                }
                else
                {
                    current += c;
                }
            }

            result.Add(current);
            return result.ToArray();
        }

        private DataTable LoadExcelAsDataTable(string filePath)
        {
            using var wb = new XLWorkbook(filePath);
            var ws = wb.Worksheet(1);
            var dt = new DataTable();
            bool first = true;

            foreach (var row in ws.RowsUsed())
            {
                if (first)
                {
                    foreach (var cell in row.CellsUsed())
                    {
                        string colName = cell.Value.ToString().Trim();
                        if (!string.IsNullOrEmpty(colName) &&
                            !dt.Columns.Contains(colName))
                            dt.Columns.Add(colName);
                    }
                    first = false;
                }
                else
                {
                    if (dt.Columns.Count == 0) continue;

                    var newRow = dt.NewRow();
                    for (int i = 0; i < dt.Columns.Count; i++)
                    {
                        var cell = row.Cell(i + 1);
                        newRow[i] = cell.DataType == XLDataType.DateTime
                            ? cell.GetDateTime().ToString("MM/dd/yyyy")
                            : cell.Value.ToString().Trim();
                    }
                    dt.Rows.Add(newRow);
                }
            }

            return dt;
        }

        private void SaveDataTableToExcel(DataTable dt, string path)
        {
            using var wb = new XLWorkbook();
            var ws = wb.Worksheets.Add("Sheet1");

            for (int i = 0; i < dt.Columns.Count; i++)
            {
                var cell = ws.Cell(1, i + 1);
                cell.Value = dt.Columns[i].ColumnName;
                cell.Style.Font.Bold = true;
                cell.Style.Fill.BackgroundColor = XLColor.DarkBlue;
                cell.Style.Font.FontColor = XLColor.White;
                cell.Style.Alignment.Horizontal =
                    XLAlignmentHorizontalValues.Center;
                cell.Style.Border.OutsideBorder = XLBorderStyleValues.Thin;
            }

            for (int r = 0; r < dt.Rows.Count; r++)
            {
                for (int c = 0; c < dt.Columns.Count; c++)
                {
                    var cell = ws.Cell(r + 2, c + 1);
                    string value = dt.Rows[r][c]?.ToString() ?? "";

                    cell.Value = FormatCellValue(
                        dt.Columns[c].ColumnName, value);
                    cell.Style.Border.OutsideBorder =
                        XLBorderStyleValues.Thin;
                }
            }

            ws.Columns().AdjustToContents();
            ws.SheetView.FreezeRows(1);
            wb.SaveAs(path);
        }

        private void SaveWithHighlight(DataTable dt, string path,
            List<string> duplicatePatNums,
            Dictionary<string, XLColor> patColorMap,
            DataTable baseTable, DataTable newTable,
            DataTable baseOnly, DataTable skippedPatients,
            DataTable addons,
            int totalRemovedCount, int totalOriginalCount,
            DateTime cutoffDate,
            DataTable baseRemovedData, DataTable finalRemovedData)
        {
            using var wb = new XLWorkbook();
            var ws = wb.Worksheets.Add("Sheet1");

            for (int i = 0; i < dt.Columns.Count; i++)
            {
                var cell = ws.Cell(1, i + 1);
                cell.Value = dt.Columns[i].ColumnName;
                cell.Style.Font.Bold = true;
                cell.Style.Fill.BackgroundColor = XLColor.DarkBlue;
                cell.Style.Font.FontColor = XLColor.White;
                cell.Style.Alignment.Horizontal =
                    XLAlignmentHorizontalValues.Center;
                cell.Style.Border.OutsideBorder = XLBorderStyleValues.Thin;
            }

            int patNumColIndex = -1;
            for (int i = 0; i < dt.Columns.Count; i++)
            {
                if (dt.Columns[i].ColumnName == "Pat #")
                {
                    patNumColIndex = i;
                    break;
                }
            }

            for (int r = 0; r < dt.Rows.Count; r++)
            {
                string currentPatNum = patNumColIndex >= 0
                    ? NormalizeValue(dt.Rows[r][patNumColIndex])
                    : "";

                bool isDuplicate = patColorMap.ContainsKey(currentPatNum);

                for (int c = 0; c < dt.Columns.Count; c++)
                {
                    var cell = ws.Cell(r + 2, c + 1);
                    string value = dt.Rows[r][c]?.ToString() ?? "";

                    cell.Value = FormatCellValue(
                        dt.Columns[c].ColumnName, value);

                    if (isDuplicate)
                    {
                        cell.Style.Fill.BackgroundColor =
                            patColorMap[currentPatNum];
                        cell.Style.Font.Bold = true;
                    }

                    cell.Style.Border.OutsideBorder =
                        XLBorderStyleValues.Thin;
                }
            }

            ws.Columns().AdjustToContents();
            ws.SheetView.FreezeRows(1);

            BuildSummarySheet(wb, dt, duplicatePatNums,
                patColorMap, patNumColIndex, path,
                baseTable, newTable, baseOnly,
                skippedPatients, addons,
                totalRemovedCount, totalOriginalCount,
                cutoffDate, baseRemovedData, finalRemovedData);

            wb.SaveAs(path);
        }

        private string FormatCellValue(string columnName, string value)
        {
            if (columnName.Equals("Date", StringComparison.OrdinalIgnoreCase)
                && DateTime.TryParse(value, out DateTime date))
                return date.ToString("MM/dd/yyyy");

            if (columnName.Equals("Pat Birthdate",
                StringComparison.OrdinalIgnoreCase)
                && DateTime.TryParse(value, out DateTime bDate))
                return bDate.ToString("MM/dd/yyyy");

            return value;
        }

        private void BuildSummarySheet(XLWorkbook wb, DataTable dt,
            List<string> duplicatePatNums,
            Dictionary<string, XLColor> patColorMap,
            int patNumColIndex, string path,
            DataTable baseTable, DataTable newTable,
            DataTable baseOnly, DataTable skippedPatients,
            DataTable addons,
            int totalRemovedCount, int totalOriginalCount,
            DateTime cutoffDate,
            DataTable baseRemovedData, DataTable finalRemovedData)
        {
            var ws = wb.Worksheets.Add("Summary");
            int row = 1;

            ws.Cell(row, 1).Value = "SUMMARY REPORT";
            ws.Cell(row, 1).Style.Font.Bold = true;
            ws.Cell(row, 1).Style.Font.FontSize = 16;
            ws.Cell(row, 1).Style.Font.FontColor = XLColor.DarkBlue;
            row += 2;

            ws.Cell(row, 1).Value = "PROCESS DESCRIPTION:";
            ws.Cell(row, 1).Style.Font.Bold = true;
            ws.Cell(row, 1).Style.Font.FontSize = 11;
            ws.Cell(row, 1).Style.Fill.BackgroundColor = XLColor.LightCyan;
            row++;

            ws.Cell(row, 1).Value =
                "All patients from the New File have been cross-checked against " +
                "each patient in the Base File using the Pat # field. " +
                "The Addons (new patients not found in the Base File) have been " +
                "separated. Duplicate Pat # entries within the Addons have been " +
                "identified, grouped, and highlighted with unique colors for " +
                "easy identification.";
            ws.Range(ws.Cell(row, 1), ws.Cell(row, 6)).Merge();
            ws.Cell(row, 1).Style.Alignment.WrapText = true;
            ws.Cell(row, 1).Style.Font.Italic = true;
            ws.Row(row).Height = 60;
            row += 2;

            ws.Cell(row, 1).Value = "OVERVIEW";
            ws.Cell(row, 1).Style.Font.Bold = true;
            ws.Cell(row, 1).Style.Font.FontSize = 12;
            ws.Cell(row, 1).Style.Fill.BackgroundColor = XLColor.DarkBlue;
            ws.Cell(row, 1).Style.Font.FontColor = XLColor.White;
            ws.Cell(row, 2).Style.Fill.BackgroundColor = XLColor.DarkBlue;
            row++;

            ws.Cell(row, 1).Value = "Total Base File Patients:";
            ws.Cell(row, 1).Style.Font.Bold = true;
            ws.Cell(row, 2).Value = baseTable.Rows.Count;
            row++;

            ws.Cell(row, 1).Value = "Total New File Patients:";
            ws.Cell(row, 1).Style.Font.Bold = true;
            ws.Cell(row, 2).Value = newTable.Rows.Count;
            row++;

            ws.Cell(row, 1).Value = "Addon Patients (New Only):";
            ws.Cell(row, 1).Style.Font.Bold = true;
            ws.Cell(row, 2).Value = addons.Rows.Count;
            ws.Cell(row, 1).Style.Font.FontColor = XLColor.Green;
            row++;

            ws.Cell(row, 1).Value = "Patients Only in Base (Not in New):";
            ws.Cell(row, 1).Style.Font.Bold = true;
            ws.Cell(row, 2).Value = baseOnly.Rows.Count;
            ws.Cell(row, 1).Style.Font.FontColor = XLColor.Red;
            row++;

            ws.Cell(row, 1).Value = "Skipped Patients (In Both Files):";
            ws.Cell(row, 1).Style.Font.Bold = true;
            ws.Cell(row, 2).Value = skippedPatients.Rows.Count;
            ws.Cell(row, 1).Style.Font.FontColor = XLColor.OrangeRed;
            row++;

            ws.Cell(row, 1).Value = "Duplicate Pat# Groups in Output:";
            ws.Cell(row, 1).Style.Font.Bold = true;
            ws.Cell(row, 2).Value = duplicatePatNums.Count;
            row++;

            ws.Cell(row, 1).Value = "Final Output Total:";
            ws.Cell(row, 1).Style.Font.Bold = true;
            ws.Cell(row, 2).Value = dt.Rows.Count;
            row += 2;

            if (totalRemovedCount > 0)
            {
                ws.Cell(row, 1).Value = "DATA CLEANUP REPORT";
                ws.Cell(row, 1).Style.Font.Bold = true;
                ws.Cell(row, 1).Style.Font.FontSize = 12;
                ws.Cell(row, 1).Style.Fill.BackgroundColor = XLColor.Purple;
                ws.Cell(row, 1).Style.Font.FontColor = XLColor.White;
                ws.Range(ws.Cell(row, 1), ws.Cell(row, 7)).Merge();
                row++;

                ws.Cell(row, 1).Value =
                    $"The data exceeded the maximum limit of {MAX_ROW_LIMIT} rows. " +
                    $"To maintain performance and keep the file manageable, all records " +
                    $"older than {KEEP_DAYS} days (before {cutoffDate:MM/dd/yyyy}) have been " +
                    $"automatically removed. Only the most recent {KEEP_DAYS} days of data " +
                    $"is retained in the output files.";
                ws.Range(ws.Cell(row, 1), ws.Cell(row, 7)).Merge();
                ws.Cell(row, 1).Style.Alignment.WrapText = true;
                ws.Cell(row, 1).Style.Font.Italic = true;
                ws.Cell(row, 1).Style.Font.FontColor = XLColor.Purple;
                ws.Row(row).Height = 60;
                row++;

                ws.Cell(row, 1).Value = "Row Limit Threshold:";
                ws.Cell(row, 1).Style.Font.Bold = true;
                ws.Cell(row, 2).Value = MAX_ROW_LIMIT;
                row++;

                ws.Cell(row, 1).Value = "Retention Period:";
                ws.Cell(row, 1).Style.Font.Bold = true;
                ws.Cell(row, 2).Value = $"{KEEP_DAYS} days";
                row++;

                ws.Cell(row, 1).Value = "Cutoff Date:";
                ws.Cell(row, 1).Style.Font.Bold = true;
                ws.Cell(row, 2).Value = cutoffDate.ToString("MM/dd/yyyy");
                row++;

                ws.Cell(row, 1).Value = "Total Rows Removed:";
                ws.Cell(row, 1).Style.Font.Bold = true;
                ws.Cell(row, 2).Value = totalRemovedCount;
                ws.Cell(row, 1).Style.Font.FontColor = XLColor.Red;
                row++;

                ws.Cell(row, 1).Value = "Rows After Cleanup:";
                ws.Cell(row, 1).Style.Font.Bold = true;
                ws.Cell(row, 2).Value = dt.Rows.Count;
                ws.Cell(row, 1).Style.Font.FontColor = XLColor.Green;
                row += 2;

                DataTable allRemoved = null;
                if (baseRemovedData != null && baseRemovedData.Rows.Count > 0)
                    allRemoved = baseRemovedData;
                if (finalRemovedData != null && finalRemovedData.Rows.Count > 0)
                {
                    if (allRemoved == null)
                        allRemoved = finalRemovedData;
                    else
                    {
                        foreach (DataRow dr in finalRemovedData.Rows)
                            allRemoved.ImportRow(dr);
                    }
                }

                if (allRemoved != null && allRemoved.Rows.Count > 0)
                {
                    ws.Cell(row, 1).Value = "REMOVED PATIENTS (OLDER THAN " + KEEP_DAYS + " DAYS)";
                    ws.Cell(row, 1).Style.Font.Bold = true;
                    ws.Cell(row, 1).Style.Font.FontSize = 11;
                    ws.Cell(row, 1).Style.Fill.BackgroundColor = XLColor.DarkRed;
                    ws.Cell(row, 1).Style.Font.FontColor = XLColor.White;
                    ws.Range(ws.Cell(row, 1), ws.Cell(row, 8)).Merge();
                    row++;

                    string[] removedInfoColumns = { "Pat #", "Pat F Name", "Pat L Name",
                        "Pat Birthdate", "Date", "Appt Type" };

                    int rColIdx = 1;
                    foreach (string col in removedInfoColumns)
                    {
                        if (allRemoved.Columns.Contains(col))
                        {
                            ws.Cell(row, rColIdx).Value = col;
                            ws.Cell(row, rColIdx).Style.Font.Bold = true;
                            ws.Cell(row, rColIdx).Style.Fill.BackgroundColor = XLColor.IndianRed;
                            ws.Cell(row, rColIdx).Style.Font.FontColor = XLColor.White;
                            ws.Cell(row, rColIdx).Style.Border.OutsideBorder = XLBorderStyleValues.Thin;
                            rColIdx++;
                        }
                    }

                    ws.Cell(row, rColIdx).Value = "Why Removed";
                    ws.Cell(row, rColIdx).Style.Font.Bold = true;
                    ws.Cell(row, rColIdx).Style.Fill.BackgroundColor = XLColor.IndianRed;
                    ws.Cell(row, rColIdx).Style.Font.FontColor = XLColor.White;
                    ws.Cell(row, rColIdx).Style.Border.OutsideBorder = XLBorderStyleValues.Thin;
                    row++;

                    int maxRemovedDisplay = Math.Min(allRemoved.Rows.Count, 500);
                    for (int i = 0; i < maxRemovedDisplay; i++)
                    {
                        DataRow dataRow = allRemoved.Rows[i];
                        rColIdx = 1;
                        foreach (string col in removedInfoColumns)
                        {
                            if (allRemoved.Columns.Contains(col))
                            {
                                string value = dataRow[col]?.ToString() ?? "";
                                ws.Cell(row, rColIdx).Value = FormatCellValue(col, value);
                                ws.Cell(row, rColIdx).Style.Fill.BackgroundColor = XLColor.LavenderBlush;
                                ws.Cell(row, rColIdx).Style.Border.OutsideBorder = XLBorderStyleValues.Thin;
                                rColIdx++;
                            }
                        }

                        string patDate = allRemoved.Columns.Contains("Date")
                            ? dataRow["Date"]?.ToString() ?? "Unknown" : "Unknown";
                        string patNum = allRemoved.Columns.Contains("Pat #")
                            ? dataRow["Pat #"]?.ToString() ?? "" : "";
                        string patName = "";
                        if (allRemoved.Columns.Contains("Pat F Name"))
                            patName += dataRow["Pat F Name"]?.ToString() ?? "";
                        if (allRemoved.Columns.Contains("Pat L Name"))
                            patName += " " + (dataRow["Pat L Name"]?.ToString() ?? "");

                        ws.Cell(row, rColIdx).Value =
                            $"Pat# {patNum} ({patName.Trim()}) appointment date {patDate} " +
                            $"is older than {KEEP_DAYS} days (before {cutoffDate:MM/dd/yyyy}). " +
                            $"Removed to keep data within {KEEP_DAYS}-day retention limit.";
                        ws.Cell(row, rColIdx).Style.Fill.BackgroundColor = XLColor.LavenderBlush;
                        ws.Cell(row, rColIdx).Style.Border.OutsideBorder = XLBorderStyleValues.Thin;
                        ws.Cell(row, rColIdx).Style.Font.Italic = true;
                        ws.Cell(row, rColIdx).Style.Font.FontColor = XLColor.DarkRed;
                        row++;
                    }

                    if (allRemoved.Rows.Count > maxRemovedDisplay)
                    {
                        ws.Cell(row, 1).Value =
                            $"... and {allRemoved.Rows.Count - maxRemovedDisplay} more removed rows " +
                            $"(showing first {maxRemovedDisplay} only)";
                        ws.Cell(row, 1).Style.Font.Italic = true;
                        ws.Cell(row, 1).Style.Font.FontColor = XLColor.Gray;
                        row++;
                    }

                    row++;
                }
            }

            if (duplicatePatNums.Count > 0)
            {
                ws.Cell(row, 1).Value = "DUPLICATE PAT# DETAILS";
                ws.Cell(row, 1).Style.Font.Bold = true;
                ws.Cell(row, 1).Style.Font.FontSize = 12;
                ws.Cell(row, 1).Style.Fill.BackgroundColor = XLColor.DarkBlue;
                ws.Cell(row, 1).Style.Font.FontColor = XLColor.White;
                ws.Cell(row, 2).Style.Fill.BackgroundColor = XLColor.DarkBlue;
                ws.Cell(row, 3).Style.Fill.BackgroundColor = XLColor.DarkBlue;
                row++;

                ws.Cell(row, 1).Value = "Duplicate Pat#";
                ws.Cell(row, 1).Style.Font.Bold = true;
                ws.Cell(row, 2).Value = "Color";
                ws.Cell(row, 2).Style.Font.Bold = true;
                ws.Cell(row, 3).Value = "Occurrences";
                ws.Cell(row, 3).Style.Font.Bold = true;
                row++;

                for (int i = 0; i < duplicatePatNums.Count; i++)
                {
                    string patNum = duplicatePatNums[i];

                    ws.Cell(row, 1).Value = patNum;
                    ws.Cell(row, 1).Style.Fill.BackgroundColor =
                        patColorMap[patNum];
                    ws.Cell(row, 1).Style.Font.Bold = true;

                    ws.Cell(row, 2).Value = "███████���";
                    ws.Cell(row, 2).Style.Fill.BackgroundColor =
                        patColorMap[patNum];
                    ws.Cell(row, 2).Style.Font.FontColor =
                        patColorMap[patNum];

                    int count = dt.AsEnumerable()
                        .Count(r => patNumColIndex >= 0 &&
                            NormalizeValue(r[patNumColIndex]) == patNum);
                    ws.Cell(row, 3).Value = count;
                    row++;
                }

                row++;
            }

            ws.Cell(row, 1).Value = "PATIENTS ONLY IN BASE FILE (NOT IN NEW FILE)";
            ws.Cell(row, 1).Style.Font.Bold = true;
            ws.Cell(row, 1).Style.Font.FontSize = 12;
            ws.Cell(row, 1).Style.Fill.BackgroundColor = XLColor.DarkRed;
            ws.Cell(row, 1).Style.Font.FontColor = XLColor.White;
            ws.Range(ws.Cell(row, 1), ws.Cell(row, 6)).Merge();
            row++;

            ws.Cell(row, 1).Value =
                "These patients exist in the Base File but were NOT found in " +
                "the New File. They may have been removed, cancelled, or were " +
                "not included in the latest data export.";
            ws.Range(ws.Cell(row, 1), ws.Cell(row, 6)).Merge();
            ws.Cell(row, 1).Style.Alignment.WrapText = true;
            ws.Cell(row, 1).Style.Font.Italic = true;
            ws.Cell(row, 1).Style.Font.FontColor = XLColor.DarkRed;
            ws.Row(row).Height = 40;
            row++;

            if (baseOnly.Rows.Count > 0)
            {
                string[] infoColumns = { "Pat #", "Pat F Name", "Pat L Name",
                    "Pat Birthdate", "Date", "Appt Type" };

                int colIdx = 1;
                foreach (string col in infoColumns)
                {
                    if (baseOnly.Columns.Contains(col))
                    {
                        ws.Cell(row, colIdx).Value = col;
                        ws.Cell(row, colIdx).Style.Font.Bold = true;
                        ws.Cell(row, colIdx).Style.Fill.BackgroundColor =
                            XLColor.LightCoral;
                        ws.Cell(row, colIdx).Style.Border.OutsideBorder =
                            XLBorderStyleValues.Thin;
                        colIdx++;
                    }
                }
                row++;

                foreach (DataRow dataRow in baseOnly.Rows)
                {
                    colIdx = 1;
                    foreach (string col in infoColumns)
                    {
                        if (baseOnly.Columns.Contains(col))
                        {
                            string value = dataRow[col]?.ToString() ?? "";
                            ws.Cell(row, colIdx).Value =
                                FormatCellValue(col, value);
                            ws.Cell(row, colIdx).Style.Fill.BackgroundColor =
                                XLColor.MistyRose;
                            ws.Cell(row, colIdx).Style.Border.OutsideBorder =
                                XLBorderStyleValues.Thin;
                            colIdx++;
                        }
                    }
                    row++;
                }
            }
            else
            {
                ws.Cell(row, 1).Value =
                    "✅ All Base File patients are also present in the New File.";
                ws.Cell(row, 1).Style.Font.FontColor = XLColor.Green;
                ws.Cell(row, 1).Style.Font.Bold = true;
                row++;
            }

            row++;

            ws.Cell(row, 1).Value =
                "SKIPPED/FILTERED PATIENTS (EXIST IN BOTH FILES)";
            ws.Cell(row, 1).Style.Font.Bold = true;
            ws.Cell(row, 1).Style.Font.FontSize = 12;
            ws.Cell(row, 1).Style.Fill.BackgroundColor = XLColor.DarkOrange;
            ws.Cell(row, 1).Style.Font.FontColor = XLColor.White;
            ws.Range(ws.Cell(row, 1), ws.Cell(row, 7)).Merge();
            row++;

            ws.Cell(row, 1).Value =
                "These patients were found in BOTH the Base File and the New File. " +
                "Since their Pat # already exists in the Base File, they were " +
                "SKIPPED and NOT included in the Addons. This is expected behavior - " +
                "only truly new patients (Pat # not in Base) are treated as Addons.";
            ws.Range(ws.Cell(row, 1), ws.Cell(row, 7)).Merge();
            ws.Cell(row, 1).Style.Alignment.WrapText = true;
            ws.Cell(row, 1).Style.Font.Italic = true;
            ws.Cell(row, 1).Style.Font.FontColor = XLColor.DarkOrange;
            ws.Row(row).Height = 50;
            row++;

            if (skippedPatients.Rows.Count > 0)
            {
                string[] skipInfoColumns = { "Pat #", "Pat F Name", "Pat L Name",
                    "Pat Birthdate", "Date", "Appt Type", "Reason" };

                int sColIdx = 1;
                foreach (string col in skipInfoColumns)
                {
                    if (skippedPatients.Columns.Contains(col))
                    {
                        ws.Cell(row, sColIdx).Value = col;
                        ws.Cell(row, sColIdx).Style.Font.Bold = true;
                        ws.Cell(row, sColIdx).Style.Fill.BackgroundColor =
                            XLColor.Orange;
                        ws.Cell(row, sColIdx).Style.Font.FontColor =
                            XLColor.White;
                        ws.Cell(row, sColIdx).Style.Border.OutsideBorder =
                            XLBorderStyleValues.Thin;
                        sColIdx++;
                    }
                }

                ws.Cell(row, sColIdx).Value = "Why Skipped";
                ws.Cell(row, sColIdx).Style.Font.Bold = true;
                ws.Cell(row, sColIdx).Style.Fill.BackgroundColor =
                    XLColor.Orange;
                ws.Cell(row, sColIdx).Style.Font.FontColor = XLColor.White;
                ws.Cell(row, sColIdx).Style.Border.OutsideBorder =
                    XLBorderStyleValues.Thin;
                row++;

                foreach (DataRow dataRow in skippedPatients.Rows)
                {
                    sColIdx = 1;
                    foreach (string col in skipInfoColumns)
                    {
                        if (skippedPatients.Columns.Contains(col))
                        {
                            string value = dataRow[col]?.ToString() ?? "";
                            ws.Cell(row, sColIdx).Value =
                                FormatCellValue(col, value);
                            ws.Cell(row, sColIdx).Style.Fill.BackgroundColor =
                                XLColor.LemonChiffon;
                            ws.Cell(row, sColIdx).Style.Border.OutsideBorder =
                                XLBorderStyleValues.Thin;
                            sColIdx++;
                        }
                    }

                    string patNum = skippedPatients.Columns.Contains("Pat #")
                        ? dataRow["Pat #"]?.ToString() ?? "" : "";
                    string patName = "";
                    if (skippedPatients.Columns.Contains("Pat F Name"))
                        patName += dataRow["Pat F Name"]?.ToString() ?? "";
                    if (skippedPatients.Columns.Contains("Pat L Name"))
                        patName += " " + (dataRow["Pat L Name"]?.ToString() ?? "");

                    ws.Cell(row, sColIdx).Value =
                        $"Pat# {patNum} ({patName.Trim()}) already exists in " +
                        $"Base File. Skipped because this is not a new patient.";
                    ws.Cell(row, sColIdx).Style.Fill.BackgroundColor =
                        XLColor.LemonChiffon;
                    ws.Cell(row, sColIdx).Style.Border.OutsideBorder =
                        XLBorderStyleValues.Thin;
                    ws.Cell(row, sColIdx).Style.Font.Italic = true;
                    ws.Cell(row, sColIdx).Style.Font.FontColor =
                        XLColor.DarkGoldenrod;
                    row++;
                }
            }
            else
            {
                ws.Cell(row, 1).Value =
                    "✅ No patients were skipped. All New File patients are " +
                    "unique (not in Base File).";
                ws.Cell(row, 1).Style.Font.FontColor = XLColor.Green;
                ws.Cell(row, 1).Style.Font.Bold = true;
                row++;
            }

            row++;

            ws.Cell(row, 1).Value = "GENERATED INFORMATION";
            ws.Cell(row, 1).Style.Font.Bold = true;
            ws.Cell(row, 1).Style.Font.FontSize = 11;
            ws.Cell(row, 1).Style.Fill.BackgroundColor = XLColor.DarkBlue;
            ws.Cell(row, 1).Style.Font.FontColor = XLColor.White;
            row++;

            ws.Cell(row, 1).Value = "Generated:";
            ws.Cell(row, 1).Style.Font.Bold = true;
            ws.Cell(row, 2).Value =
                DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss");
            row++;

            ws.Cell(row, 1).Value = "Base File(s):";
            ws.Cell(row, 1).Style.Font.Bold = true;
            ws.Cell(row, 2).Value = string.Join(", ",
                baseFilePaths.Select(f => Path.GetFileName(f)));
            row++;

            ws.Cell(row, 1).Value = "New File(s):";
            ws.Cell(row, 1).Style.Font.Bold = true;
            ws.Cell(row, 2).Value = string.Join(", ",
                newFilePaths.Select(f => Path.GetFileName(f)));
            row++;

            ws.Cell(row, 1).Value = "Saved to:";
            ws.Cell(row, 1).Style.Font.Bold = true;
            ws.Cell(row, 2).Value = Path.GetDirectoryName(path);
            row++;

            ws.Cell(row, 1).Value = "Data Retention Policy:";
            ws.Cell(row, 1).Style.Font.Bold = true;
            ws.Cell(row, 2).Value = $"Max {MAX_ROW_LIMIT} rows, keep last {KEEP_DAYS} days";
            row += 2;

            ws.Cell(row, 1).Value =
                "Note: Each duplicate Pat# group has a unique color. " +
                "All patients have been cross-checked. Addons contain ONLY " +
                "patients whose Pat # does not exist in the Base File. " +
                $"If data exceeds {MAX_ROW_LIMIT} rows, records older than {KEEP_DAYS} days " +
                "are automatically removed to maintain performance.";
            ws.Range(ws.Cell(row, 1), ws.Cell(row, 7)).Merge();
            ws.Cell(row, 1).Style.Font.Italic = true;
            ws.Cell(row, 1).Style.Font.FontColor = XLColor.Gray;
            ws.Cell(row, 1).Style.Alignment.WrapText = true;
            ws.Row(row).Height = 50;

            ws.Columns().AdjustToContents();

            for (int c = 1; c <= 8; c++)
            {
                if (ws.Column(c).Width < 15)
                    ws.Column(c).Width = 15;
            }
        }

        private void UpdateStatus(string message)
        {
            if (this.InvokeRequired)
            {
                this.Invoke(new Action(() => {
                    lblStatus.Text = message;
                    lblStatus.Refresh();
                }));
            }
            else
            {
                lblStatus.Text = message;
                lblStatus.Refresh();
            }
        }
    }

    internal class WorkerResult
    {
        public bool Success { get; set; }
        public string Message { get; set; }
        public string ErrorMessage { get; set; }
        public bool IsNoAddons { get; set; }
        public string TodayFolder { get; set; }
    }

    internal static class NativeMethods
    {
        [DllImport("shell32.dll")]
        public static extern void SHChangeNotify(
            int wEventId, int uFlags, IntPtr dwItem1, IntPtr dwItem2);
    }
}
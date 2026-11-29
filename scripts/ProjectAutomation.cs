using System;
using System.Collections.Generic;
using System.IO;
using System.Text;
using System.Windows.Forms;
using Eplan.EplApi.ApplicationFramework;
using Eplan.EplApi.Scripting;

public class ProjectAutomation
{
    private const string GlobalCfg = @"E:\eplan_files\EplanSctripts\scripts\Startup_Rules.cfg";
    private const string StateFile = @"E:\eplan_files\EplanSctripts\scripts\current_project.txt";
    private const string ProjectCfgName = "Startup_Rules.cfg";

    // =================== config helpers ===================

    private static Dictionary<string, string> ParseFile(string path)
    {
        Dictionary<string, string> d = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        if (!File.Exists(path)) return d;
        foreach (string raw in File.ReadAllLines(path))
        {
            string line = raw.Trim();
            if (line == "" || line.StartsWith("#")) continue;
            int eq = line.IndexOf('=');
            if (eq <= 0) continue;
            d[line.Substring(0, eq).Trim()] = line.Substring(eq + 1).Trim();
        }
        return d;
    }

    private static string Cfg(Dictionary<string, string> c, string key)
    {
        string v;
        if (!c.TryGetValue(key, out v) || v == "")
            throw new Exception("Missing config value: " + key);
        return v;
    }

    private static string CfgOpt(Dictionary<string, string> c, string key)
    {
        string v;
        return c.TryGetValue(key, out v) ? v : "";
    }

    private static string ReadState()
    {
        return File.Exists(StateFile) ? File.ReadAllText(StateFile).Trim() : "";
    }

    // withProject=false: global template only. true: template + current project's values.
    private static Dictionary<string, string> LoadCfg(bool withProject)
    {
        if (!File.Exists(GlobalCfg)) throw new Exception("Config template not found: " + GlobalCfg);
        Dictionary<string, string> c = ParseFile(GlobalCfg);
        if (withProject)
        {
            string folder = ReadState();
            if (folder == "") throw new Exception("No current project. Run ProjInit first.");
            string pc = Path.Combine(Path.Combine(folder, Cfg(c, "ConfigFolder")), ProjectCfgName);
            if (!File.Exists(pc)) throw new Exception("Project config not found:\n" + pc + "\n\nRun ProjInit first.");
            foreach (KeyValuePair<string, string> kv in ParseFile(pc)) c[kv.Key] = kv.Value;
        }
        return c;
    }

    private static void Log(Dictionary<string, string> c, string text)
    {
        try
        {
            string root = CfgOpt(c, "ProjectFolder");
            if (root == "") return;
            string dir = Path.Combine(root, Cfg(c, "ConfigFolder"));
            Directory.CreateDirectory(dir);
            File.AppendAllText(Path.Combine(dir, "automation.log"),
                DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss") + "  " + text + "\r\n");
        }
        catch { }
    }

    // =================== EPLAN helpers ===================

    private static void Run(string action, params string[] kv)
    {
        ActionCallingContext acc = new ActionCallingContext();
        for (int i = 0; i + 1 < kv.Length; i += 2) acc.AddParameter(kv[i], kv[i + 1]);
        CommandLineInterpreter cli = new CommandLineInterpreter();
        if (!cli.Execute(action, acc))
            throw new Exception("Action '" + action + "' did not succeed.");
    }

    // spec: "10014" or "10901:6" (id:index)
    private static void SetProp(string spec, string value)
    {
        string id = spec;
        string idx = "0";
        int p = spec.IndexOf(':');
        if (p >= 0) { id = spec.Substring(0, p); idx = spec.Substring(p + 1); }
        Run("XEsSetProjectPropertyAction", "PropertyId", id, "PropertyIndex", idx, "PropertyValue", value);
    }

    // =================== dialogs ===================

    private static string[] AskValues(string title, string[] labels, string[] defaults)
    {
        Form f = new Form();
        f.Text = title;
        f.Width = 400;
        f.StartPosition = FormStartPosition.CenterScreen;
        f.FormBorderStyle = FormBorderStyle.FixedDialog;
        f.MinimizeBox = false;
        f.MaximizeBox = false;
        f.TopMost = true;

        TextBox[] tbs = new TextBox[labels.Length];
        for (int i = 0; i < labels.Length; i++)
        {
            Label l = new Label();
            l.Text = labels[i];
            l.Left = 12; l.Top = 12 + i * 50; l.Width = 360;
            TextBox tb = new TextBox();
            tb.Left = 12; tb.Top = 32 + i * 50; tb.Width = 360;
            tb.Text = defaults[i];
            tbs[i] = tb;
            f.Controls.Add(l);
            f.Controls.Add(tb);
        }

        int by = 20 + labels.Length * 50;
        Button ok = new Button();
        ok.Text = "OK"; ok.Left = 216; ok.Top = by; ok.Width = 75;
        ok.DialogResult = DialogResult.OK;
        Button cancel = new Button();
        cancel.Text = "Cancel"; cancel.Left = 297; cancel.Top = by; cancel.Width = 75;
        cancel.DialogResult = DialogResult.Cancel;
        f.Controls.Add(ok);
        f.Controls.Add(cancel);
        f.AcceptButton = ok;
        f.CancelButton = cancel;
        f.Height = by + 90;

        string[] result = null;
        if (f.ShowDialog() == DialogResult.OK)
        {
            result = new string[labels.Length];
            for (int i = 0; i < labels.Length; i++) result[i] = tbs[i].Text.Trim();
        }
        f.Dispose();
        return result;
    }

    // =================== project info (shared) ===================

    private static void ProjInfo(Dictionary<string, string> c, string which,
                                 out string name, out string backup, out string elk)
    {
        string root = Cfg(c, "ProjectFolder");
        string dir;
        if (string.Equals(which, "Preorder", StringComparison.OrdinalIgnoreCase))
        {
            dir = Path.Combine(root, Cfg(c, "ReleasesFolder"));
            name = Cfg(c, "PreorderProjectName");
            backup = Path.Combine(dir, Cfg(c, "PreorderBackupFile"));
        }
        else
        {
            dir = root;
            name = Cfg(c, "MainProjectName");
            backup = Path.Combine(root, Cfg(c, "MainBackupFile"));
        }
        elk = Path.Combine(dir, name + ".elk");
    }

    // Shared by the Preorder and Main actions
    private static string EnsureProject(Dictionary<string, string> c, string which)
    {
        string name, backup, elk;
        ProjInfo(c, which, out name, out backup, out elk);
        string root = Cfg(c, "ProjectFolder");
        string marker = Path.Combine(Path.Combine(root, Cfg(c, "ConfigFolder")), name + ".configured");
        StringBuilder sb = new StringBuilder();

        if (!File.Exists(elk))
        {
            if (!File.Exists(backup)) throw new Exception("Backup file not found:\n" + backup);
            Run("restore", "TYPE", "PROJECT", "ARCHIVENAME", backup, "PROJECTNAME", elk, "UNPACKPROJECT", "0");
            if (!File.Exists(elk)) throw new Exception("Restore finished but the project file was not found:\n" + elk);
            sb.AppendLine(name + ": restored from backup.");
        }
        else
        {
            sb.AppendLine(name + ": project already exists, not restored again.");
        }

        Run("ProjectOpen", "Project", elk);
        sb.AppendLine(name + ": opened.");

        if (!File.Exists(marker))
        {
            SetProp(Cfg(c, "ProjectNumberProperty"), Cfg(c, "ProjectNumber"));
            SetProp(Cfg(c, "ProjectNameProperty"), Cfg(c, "ProjectName"));
            SetProp(Cfg(c, "MachineNumberProperty"), Cfg(c, "MachineNumber"));
            File.WriteAllText(marker, "configured " + DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss"));
            sb.AppendLine(name + ": project number, name and machine number set.");
        }
        else
        {
            sb.AppendLine(name + ": already configured, properties left untouched.");
        }
        Log(c, sb.ToString().Trim());
        return sb.ToString();
    }

    // =================== step implementations ===================

    // returns null if the user cancelled
    private static string DoInit()
    {
        Dictionary<string, string> c = LoadCfg(false);
        string master = Cfg(c, "MasterFolder");
        string mainSrc = Path.Combine(master, Cfg(c, "MainBackupFile"));
        string preSrc = Path.Combine(master, Cfg(c, "PreorderBackupFile"));
        if (!File.Exists(mainSrc)) throw new Exception("Master backup not found:\n" + mainSrc);
        if (!File.Exists(preSrc)) throw new Exception("Master backup not found:\n" + preSrc);

        FolderBrowserDialog fbd = new FolderBrowserDialog();
        fbd.Description = "Select the current project folder";
        string last = ReadState();
        if (last != "" && Directory.Exists(last)) fbd.SelectedPath = last;
        if (fbd.ShowDialog() != DialogResult.OK) return null;
        string root = fbd.SelectedPath;

        string cfgDir = Path.Combine(root, Cfg(c, "ConfigFolder"));
        Dictionary<string, string> prev = ParseFile(Path.Combine(cfgDir, ProjectCfgName));
        string[] v = AskValues("Project information",
            new string[] { "Project name", "Project number", "Machine number" },
            new string[] { CfgOpt(prev, "ProjectName"), CfgOpt(prev, "ProjectNumber"), CfgOpt(prev, "MachineNumber") });
        if (v == null) return null;
        for (int i = 0; i < v.Length; i++)
            if (v[i] == "") throw new Exception("All three fields are required.");

        string releases = Path.Combine(root, Cfg(c, "ReleasesFolder"));
        Directory.CreateDirectory(root);
        Directory.CreateDirectory(releases);
        Directory.CreateDirectory(cfgDir);
        Directory.CreateDirectory(Path.Combine(root, Cfg(c, "ReportsFolder")));
        Directory.CreateDirectory(Path.Combine(root, Cfg(c, "PdfFolder")));
        Directory.CreateDirectory(Path.Combine(root, Cfg(c, "BackupFolder")));

        StringBuilder sb = new StringBuilder();
        string mainDst = Path.Combine(root, Cfg(c, "MainBackupFile"));
        string preDst = Path.Combine(releases, Cfg(c, "PreorderBackupFile"));
        if (File.Exists(mainDst)) sb.AppendLine("Main backup already in project folder, kept.");
        else { File.Copy(mainSrc, mainDst); sb.AppendLine("Main backup copied to project folder."); }
        if (File.Exists(preDst)) sb.AppendLine("Preorder backup already in Releases, kept.");
        else { File.Copy(preSrc, preDst); sb.AppendLine("Preorder backup copied to Releases."); }

        c["ProjectFolder"] = root;
        c["ProjectName"] = v[0];
        c["ProjectNumber"] = v[1];
        c["MachineNumber"] = v[2];

        StringBuilder cfg = new StringBuilder();
        cfg.AppendLine("# Project config, created " + DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss"));
        cfg.AppendLine("# Copy of the template plus this project's values. Edit here for this project.");
        foreach (KeyValuePair<string, string> kv in c) cfg.AppendLine(kv.Key + "=" + kv.Value);
        File.WriteAllText(Path.Combine(cfgDir, ProjectCfgName), cfg.ToString());
        File.WriteAllText(StateFile, root);

        sb.AppendLine("Project config written: " + Path.Combine(cfgDir, ProjectCfgName));
        Log(c, "INIT " + sb.ToString().Trim());
        return sb.ToString();
    }

    private static string DoRelease()
    {
        Dictionary<string, string> c = LoadCfg(true);
        string which = CfgOpt(c, "ReleaseTarget");
        if (which == "") which = "Main";
        string name, backupSrc, elk;
        ProjInfo(c, which, out name, out backupSrc, out elk);
        if (!File.Exists(elk))
            throw new Exception("Project not found:\n" + elk + "\n\nRun the restore action first.");

        string pdfScheme = Cfg(c, "PdfExportScheme");   // required
        string root = Cfg(c, "ProjectFolder");
        string fmt = CfgOpt(c, "TimestampFormat");
        if (fmt == "") fmt = "yyyyMMdd_HHmmss";
        string prefix = CfgOpt(c, "FilePrefix");
        if (prefix == "") prefix = "Project";
        string ts = DateTime.Now.ToString(fmt);
        StringBuilder sb = new StringBuilder();

        Run("ProjectOpen", "Project", elk);

        // 1. reports
        Run("reports", "TYPE", "PROJECT", "PROJECTNAME", elk);
        sb.AppendLine("Reports updated.");

        // 1b. optional: report pages as PDF into Reports\Reports_<ts>
        string repScheme = CfgOpt(c, "ReportPdfScheme");
        if (repScheme != "")
        {
            string rdir = Path.Combine(Path.Combine(root, Cfg(c, "ReportsFolder")), "Reports_" + ts);
            Directory.CreateDirectory(rdir);
            string rfile = Path.Combine(rdir, "Reports_" + ts + ".pdf");
            Run("export", "TYPE", "PDFPROJECTSCHEME", "PROJECTNAME", elk, "EXPORTFILE", rfile, "EXPORTSCHEME", repScheme);
            sb.AppendLine("Report PDF: " + rfile + (File.Exists(rfile) ? "" : "   (file not found!)"));
        }

        // 2. PDF
        string pdfDir = Path.Combine(root, Cfg(c, "PdfFolder"));
        Directory.CreateDirectory(pdfDir);
        string pdf = Path.Combine(pdfDir, prefix + "_" + ts + ".pdf");
        Run("export", "TYPE", "PDFPROJECTSCHEME", "PROJECTNAME", elk, "EXPORTFILE", pdf, "EXPORTSCHEME", pdfScheme);
        sb.AppendLine("PDF: " + pdf + (File.Exists(pdf) ? "" : "   (file not found!)"));

        // 3. backup
        string bdir = Path.Combine(root, Cfg(c, "BackupFolder"));
        Directory.CreateDirectory(bdir);
        string ext = CfgOpt(c, "BackupArchiveExtension");
        if (ext == "") ext = ".zw1";
        string archive = prefix + "_" + ts + ext;
        Run("backup", "TYPE", "PROJECT", "PROJECTNAME", elk, "DESTINATIONPATH", bdir,
            "ARCHIVENAME", archive, "BACKUPMETHOD", "BACKUP", "BACKUPAMOUNT", "BACKUPAMOUNT_ALL",
            "COMPRESSPRJ", "0", "INCLEXTDOCS", "1");
        string bfile = Path.Combine(bdir, archive);
        sb.AppendLine("Backup: " + bfile + (File.Exists(bfile) ? "" : "   (file not found!)"));

        Log(c, "RELEASE " + sb.ToString().Trim());
        return sb.ToString();
    }

    // =================== actions ===================

    [DeclareAction("ProjInit")]
    public void ProjInit()
    {
        try
        {
            string r = DoInit();
            MessageBox.Show(r == null ? "Cancelled." : "Initialization done.\n\n" + r);
        }
        catch (Exception ex) { MessageBox.Show("ProjInit ERROR:\n" + ex.Message); }
    }

    [DeclareAction("ProjPreorder")]
    public void ProjPreorder()
    {
        try { MessageBox.Show(EnsureProject(LoadCfg(true), "Preorder")); }
        catch (Exception ex) { MessageBox.Show("ProjPreorder ERROR:\n" + ex.Message); }
    }

    [DeclareAction("ProjMain")]
    public void ProjMain()
    {
        try { MessageBox.Show(EnsureProject(LoadCfg(true), "Main")); }
        catch (Exception ex) { MessageBox.Show("ProjMain ERROR:\n" + ex.Message); }
    }

    [DeclareAction("ProjRelease")]
    public void ProjRelease()
    {
        try { MessageBox.Show("Release done.\n\n" + DoRelease()); }
        catch (Exception ex) { MessageBox.Show("ProjRelease ERROR:\n" + ex.Message); }
    }

    [DeclareAction("ProjRunAll")]
    public void ProjRunAll()
    {
        StringBuilder sb = new StringBuilder();
        string step = "Init";
        try
        {
            string r = DoInit();
            if (r == null) { MessageBox.Show("Cancelled."); return; }
            sb.AppendLine("[Init]\n" + r);

            step = "Preorder";
            sb.AppendLine("[Preorder]\n" + EnsureProject(LoadCfg(true), "Preorder"));

            step = "Main";
            sb.AppendLine("[Main]\n" + EnsureProject(LoadCfg(true), "Main"));

            step = "Release";
            sb.AppendLine("[Release]\n" + DoRelease());

            MessageBox.Show("ALL STEPS DONE.\n\n" + sb.ToString());
        }
        catch (Exception ex)
        {
            MessageBox.Show("STOPPED at step '" + step + "':\n" + ex.Message + "\n\nCompleted so far:\n" + sb.ToString());
        }
    }
}
using System;
using System.Collections.Generic;
using System.IO;
using System.Reflection;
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

    private static string CfgDef(Dictionary<string, string> c, string key, string def)
    {
        string v = CfgOpt(c, key);
        return v == "" ? def : v;
    }

    // 1 / true / yes = on, 0 / false / no = off, missing = default
    private static bool On(Dictionary<string, string> c, string key, bool def)
    {
        string v = CfgOpt(c, key).ToLowerInvariant();
        if (v == "") return def;
        return v == "1" || v == "true" || v == "yes" || v == "on";
    }

    private static string ReadState()
    {
        return File.Exists(StateFile) ? File.ReadAllText(StateFile).Trim() : "";
    }

    // template + (optionally) the current project's own config on top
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

    // Runs the action named in "<prefix>.Action" with every "<prefix>.Param.<NAME>" as a parameter.
    // Tokens like {file} in the values are replaced. Empty values are skipped.
    private static void RunStep(Dictionary<string, string> c, string prefix, Dictionary<string, string> tokens)
    {
        string action = Cfg(c, prefix + ".Action");
        string paramPrefix = prefix + ".Param.";
        List<string> kv = new List<string>();
        foreach (KeyValuePair<string, string> e in c)
        {
            if (!e.Key.StartsWith(paramPrefix, StringComparison.OrdinalIgnoreCase)) continue;
            string name = e.Key.Substring(paramPrefix.Length);
            string val = e.Value;
            foreach (KeyValuePair<string, string> t in tokens)
                val = val.Replace("{" + t.Key + "}", t.Value);
            if (val == "") continue;
            kv.Add(name);
            kv.Add(val);
        }
        Run(action, kv.ToArray());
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

    // True if the current (focused) project is this one. Best effort: false if unsure.
    private static bool IsProjectOpen(string elk)
    {
        try
        {
            Assembly he = Assembly.Load("Eplan.EplApi.HEServicesu");
            Type selType = null;
            foreach (Type t in he.GetTypes())
                if (t.Name == "SelectionSet") { selType = t; break; }
            if (selType == null) return false;

            object sel = Activator.CreateInstance(selType);
            MethodInfo gcp = null;
            foreach (MethodInfo m in selType.GetMethods())
                if (m.Name == "GetCurrentProject" && m.GetParameters().Length == 1) gcp = m;
            if (gcp == null) return false;

            object prj = gcp.Invoke(sel, new object[] { false });
            if (prj == null) return false;

            string nameNoExt = Path.GetFileNameWithoutExtension(elk);
            foreach (PropertyInfo p in prj.GetType().GetProperties())
            {
                if (p.GetIndexParameters().Length > 0) continue;
                if (p.Name != "ProjectFullName" && p.Name != "ProjectName") continue;
                object val = p.GetValue(prj, null);
                if (val == null) continue;
                string s = val.ToString();
                if (string.Equals(s, elk, StringComparison.OrdinalIgnoreCase)) return true;
                if (string.Equals(s, nameNoExt, StringComparison.OrdinalIgnoreCase)) return true;
            }
        }
        catch { }
        return false;
    }

    // Opens the project unless it is already open
    private static string OpenProject(string elk)
    {
        if (IsProjectOpen(elk)) return "already open (not opened again)";
        try
        {
            Run("ProjectOpen", "Project", elk);
            return "opened";
        }
        catch (Exception ex)
        {
            if (ex.Message.IndexOf("already open", StringComparison.OrdinalIgnoreCase) >= 0)
                return "already open (not opened again)";
            throw;
        }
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

        sb.AppendLine(name + ": " + OpenProject(elk) + ".");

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

        // The project config holds only this project's values.
        // Everything else comes from the template. Add any key here to override it for this project.
        StringBuilder cfg = new StringBuilder();
        cfg.AppendLine("# Project config, written " + DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss"));
        cfg.AppendLine("# Only project values here. Add other keys below to override the template for this project.");
        cfg.AppendLine("ProjectFolder=" + root);
        cfg.AppendLine("ProjectName=" + v[0]);
        cfg.AppendLine("ProjectNumber=" + v[1]);
        cfg.AppendLine("MachineNumber=" + v[2]);
        File.WriteAllText(Path.Combine(cfgDir, ProjectCfgName), cfg.ToString());
        File.WriteAllText(StateFile, root);

        c["ProjectFolder"] = root;
        sb.AppendLine("Project config written: " + Path.Combine(cfgDir, ProjectCfgName));
        Log(c, "INIT " + sb.ToString().Trim());
        return sb.ToString();
    }

    private static string FileState(string pathNoExt)
    {
        return (File.Exists(pathNoExt + ".pdf") || File.Exists(pathNoExt)) ? "" : "   (file not found!)";
    }

    private static string DoRelease()
    {
        Dictionary<string, string> c = LoadCfg(true);
        string which = CfgDef(c, "Release.Target", "Main");
        string name, backupSrc, elk;
        ProjInfo(c, which, out name, out backupSrc, out elk);
        if (!File.Exists(elk))
            throw new Exception("Project not found:\n" + elk + "\n\nRun the restore action first.");

        string root = Cfg(c, "ProjectFolder");
        string ts = DateTime.Now.ToString(CfgDef(c, "Release.Timestamp", "yyyyMMdd_HHmmss"));
        string baseName = CfgDef(c, "Release.FileName", "Project_{ts}")
                            .Replace("{ts}", ts).Replace("{projectname}", name);

        Dictionary<string, string> tok = new Dictionary<string, string>();
        tok["project"] = elk;
        tok["projectname"] = name;
        tok["ts"] = ts;
        tok["comment"] = CfgOpt(c, "Backup.Comment");

        StringBuilder sb = new StringBuilder();
        string step = "start";
        try
        {
            if (On(c, "Release.OpenProject", false))
            {
                step = "open project";
                sb.AppendLine("Project: " + OpenProject(elk) + ".");
            }
            else
            {
                sb.AppendLine("Project: not opened by the script (the open project is used).");
            }

            if (On(c, "Release.Reports", true))
            {
                step = "reports";
                RunStep(c, "Reports", tok);
                sb.AppendLine("Reports updated.");
            }

            if (On(c, "Release.ReportPdf", false))
            {
                step = "report PDF";
                string rdir = Path.Combine(Path.Combine(root, Cfg(c, "ReportsFolder")), "Reports_" + ts);
                Directory.CreateDirectory(rdir);
                string rfile = Path.Combine(rdir, "Reports_" + ts);
                tok["dir"] = rdir;
                tok["file"] = rfile;
                tok["scheme"] = Cfg(c, "ReportPdf.Scheme");
                RunStep(c, "Pdf", tok);
                sb.AppendLine("Report PDF: " + rfile + ".pdf" + FileState(rfile));
            }

            if (On(c, "Release.Pdf", true))
            {
                step = "PDF export";
                string pdfDir = Path.Combine(root, Cfg(c, "PdfFolder"));
                Directory.CreateDirectory(pdfDir);
                string pdfFile = Path.Combine(pdfDir, baseName);
                tok["dir"] = pdfDir;
                tok["file"] = pdfFile;
                tok["scheme"] = Cfg(c, "Pdf.Scheme");
                RunStep(c, "Pdf", tok);
                sb.AppendLine("PDF: " + pdfFile + ".pdf" + FileState(pdfFile));
            }

            if (On(c, "Release.Backup", true))
            {
                step = "backup";
                string bdir = Path.Combine(root, Cfg(c, "BackupFolder"));
                Directory.CreateDirectory(bdir);
                string archive = baseName + CfgDef(c, "Backup.Extension", ".zw1");
                tok["dir"] = bdir;
                tok["archive"] = archive;
                RunStep(c, "Backup", tok);
                string bfile = Path.Combine(bdir, archive);
                sb.AppendLine("Backup: " + bfile + (File.Exists(bfile) ? "" : "   (file not found!)"));
            }
        }
        catch (Exception ex)
        {
            string done = sb.ToString();
            Log(c, "RELEASE FAILED at '" + step + "': " + ex.Message + "\r\n" + done);
            throw new Exception("Failed at step '" + step + "':\n" + ex.Message +
                                (done != "" ? "\n\nCompleted before that:\n" + done : ""));
        }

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
using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Reflection;
using System.Text;
using System.Windows.Forms;
using Eplan.EplApi.Scripting;

public class IpAutoLinker
{
    private const string ConfigFile = @"E:\eplan_files\EplanSctripts\scripts\changeID.sh";
    private const string ReportFile = @"E:\eplan_files\EplanSctripts\scripts\ip_link_report.txt";
    private const string LogFile = @"E:\eplan_files\EplanSctripts\scripts\ip_link_log.txt";
    private const bool AskConfirmation = true;   // false = run without the Yes/No question

    // ---------- data ----------

    private class Ip
    {
        public object Obj;
        public object Props;
        public string Page = "";
        public string FullName = "";
        public string Tag = "";
        public string Plant = "";
        public string CrossRef = "";
        public double X;
        public double Y;
        public bool Referenced;
    }

    private class Rule
    {
        public int Line;
        public string Page = "";
        public string Placeholder = "";
        public List<string> Targets = new List<string>();
    }

    private class RulePlan
    {
        public Rule R;
        public List<Ip> Src = new List<Ip>();
        public List<Ip> Free = new List<Ip>();
        public List<Ip> Targets = new List<Ip>();
        public int Pairs;
    }

    private class Pair
    {
        public Ip Target;
        public Ip Free;
    }

    // ---------- reflection helpers ----------

    private static Type FindType(string simpleName, params Assembly[] asms)
    {
        foreach (Assembly a in asms)
        {
            Type[] types;
            try { types = a.GetTypes(); }
            catch (ReflectionTypeLoadException ex) { types = ex.Types; }
            foreach (Type t in types)
            {
                if (t != null && t.Name == simpleName) return t;
            }
        }
        return null;
    }

    private static Type GetFunctionType(object o)
    {
        Type t = o.GetType();
        while (t != null)
        {
            if (t.FullName == "Eplan.EplApi.DataModel.Function") return t;
            t = t.BaseType;
        }
        return null;
    }

    private static PropertyInfo GetPropSafe(Type t, string name)
    {
        foreach (PropertyInfo p in t.GetProperties(BindingFlags.Public | BindingFlags.Instance))
        {
            if (p.Name == name && p.GetIndexParameters().Length == 0) return p;
        }
        return null;
    }

    private static void SetBoolProp(Type t, object obj, string name, bool value)
    {
        PropertyInfo p = GetPropSafe(t, name);
        if (p != null && p.CanWrite) p.SetValue(obj, value, null);
    }

    private static string GetPV(object props, string propName)
    {
        try
        {
            PropertyInfo pi = GetPropSafe(props.GetType(), propName);
            if (pi == null) return "";
            object pv = pi.GetValue(props, null);
            return pv == null ? "" : pv.ToString();
        }
        catch { return ""; }
    }

    // ---------- text helpers ----------

    private static string ExtractTag(string s)
    {
        if (string.IsNullOrEmpty(s)) return "";
        int idx = s.IndexOf('-');
        return idx >= 0 ? s.Substring(idx + 1) : s;
    }

    private static string PlantOf(string s)
    {
        if (string.IsNullOrEmpty(s) || s[0] != '=') return "";
        int j = s.IndexOfAny(new char[] { '+', '-', '/' }, 1);
        if (j < 0) j = s.Length;
        return s.Substring(1, j - 1);
    }

    private static double ParseD(string s)
    {
        double v;
        if (double.TryParse(s, NumberStyles.Any, CultureInfo.InvariantCulture, out v)) return v;
        return 0;
    }

    // natural compare: "/9" before "/10"
    private static int NatCmp(string a, string b)
    {
        int i = 0, j = 0;
        while (i < a.Length && j < b.Length)
        {
            if (char.IsDigit(a[i]) && char.IsDigit(b[j]))
            {
                int si = i, sj = j;
                while (i < a.Length && char.IsDigit(a[i])) i++;
                while (j < b.Length && char.IsDigit(b[j])) j++;
                string na = a.Substring(si, i - si).TrimStart('0');
                string nb = b.Substring(sj, j - sj).TrimStart('0');
                if (na.Length != nb.Length) return na.Length < nb.Length ? -1 : 1;
                int c = string.CompareOrdinal(na, nb);
                if (c != 0) return c;
            }
            else
            {
                int c = char.ToUpperInvariant(a[i]).CompareTo(char.ToUpperInvariant(b[j]));
                if (c != 0) return c;
                i++; j++;
            }
        }
        return (a.Length - i).CompareTo(b.Length - j);
    }

    private static bool SameText(string a, string b)
    {
        return string.Equals(a, b, StringComparison.OrdinalIgnoreCase);
    }

    // ---------- config ----------

    // Line format:  Page : =000+S1/320 ; Placeholder : 8* [; Targets : =000+S1/50*, =000+S1/60]
    private static List<Rule> ParseConfig(List<string> errors)
    {
        List<Rule> rules = new List<Rule>();
        if (!File.Exists(ConfigFile))
        {
            errors.Add("Config file not found: " + ConfigFile);
            return rules;
        }

        string[] lines = File.ReadAllLines(ConfigFile);
        for (int i = 0; i < lines.Length; i++)
        {
            string line = lines[i].Trim();
            if (line == "" || line.StartsWith("#")) continue;

            Rule r = new Rule();
            r.Line = i + 1;
            foreach (string seg in line.Split(';'))
            {
                if (seg.Trim() == "") continue;
                int c = seg.IndexOf(':');
                if (c < 0) { errors.Add("Line " + r.Line + ": cannot read '" + seg.Trim() + "'"); continue; }

                string key = seg.Substring(0, c).Trim().ToLowerInvariant();
                string val = seg.Substring(c + 1).Trim();
                if (key == "page") r.Page = val;
                else if (key == "placeholder") r.Placeholder = val;
                else if (key == "targets")
                {
                    foreach (string p in val.Split(','))
                    {
                        string q = p.Trim();
                        if (q != "") r.Targets.Add(q);
                    }
                }
                else errors.Add("Line " + r.Line + ": unknown field '" + key + "'");
            }

            if (r.Page == "" || r.Placeholder == "")
                errors.Add("Line " + r.Line + ": both 'Page' and 'Placeholder' are required");
            else
                rules.Add(r);
        }

        if (rules.Count == 0 && errors.Count == 0) errors.Add("No rules found in " + ConfigFile);
        return rules;
    }

    private static bool TargetPageOk(Rule r, Ip ip)
    {
        if (r.Targets.Count == 0) return true;
        foreach (string p in r.Targets)
        {
            if (p.EndsWith("*"))
            {
                if (ip.Page.StartsWith(p.Substring(0, p.Length - 1), StringComparison.OrdinalIgnoreCase)) return true;
            }
            else if (SameText(ip.Page, p)) return true;
        }
        return false;
    }

    // ---------- loading ----------

    private static List<Ip> LoadAll(Assembly he, Assembly dm, bool lockProject)
    {
        Type selType = FindType("SelectionSet", he);
        object sel = Activator.CreateInstance(selType);
        SetBoolProp(selType, sel, "LockProjectByDefault", lockProject);

        MethodInfo gcp = null;
        foreach (MethodInfo m in selType.GetMethods())
            if (m.Name == "GetCurrentProject" && m.GetParameters().Length == 1) gcp = m;
        if (gcp == null) throw new Exception("GetCurrentProject not found.");
        object project = gcp.Invoke(sel, new object[] { false });
        if (project == null) throw new Exception("No active project found. Open a project first.");

        Type finderType = FindType("DMObjectsFinder", dm);
        object finder = Activator.CreateInstance(finderType, new object[] { project });
        MethodInfo getIp = null;
        foreach (MethodInfo m in finderType.GetMethods())
            if (m.Name == "GetInterruptionPoints" && m.GetParameters().Length == 1) getIp = m;
        if (getIp == null) throw new Exception("GetInterruptionPoints not found.");

        Array all = (Array)getIp.Invoke(finder, new object[] { null });

        List<Ip> list = new List<Ip>();
        Dictionary<string, int> counts = new Dictionary<string, int>();

        foreach (object o in all)
        {
            PropertyInfo pinfo = GetPropSafe(o.GetType(), "Properties");
            if (pinfo == null) continue;
            object props = pinfo.GetValue(o, null);
            if (props == null) continue;

            Ip ip = new Ip();
            ip.Obj = o;
            ip.Props = props;
            ip.Page = GetPV(props, "INSTANCE_PAGEFULLNAME");
            ip.FullName = GetPV(props, "FUNC_FULLNAME");
            if (ip.FullName == "") ip.FullName = GetPV(props, "FUNC_IDENTNAME");
            string vis = GetPV(props, "FUNC_VISIBLENAME");
            if (vis == "") vis = ip.FullName;
            ip.Tag = ExtractTag(vis);
            ip.Plant = PlantOf(ip.FullName);
            ip.CrossRef = GetPV(props, "FUNC_CROSSREFERENCE");
            if (ip.CrossRef == "") ip.CrossRef = GetPV(props, "FUNC_MAINCROSSREFERENCE");
            ip.X = ParseD(GetPV(props, "INSTANCE_XCOORD"));
            ip.Y = ParseD(GetPV(props, "INSTANCE_YCOORD"));

            string key = ip.FullName.ToUpperInvariant();
            int c;
            counts.TryGetValue(key, out c);
            counts[key] = c + 1;
            list.Add(ip);
        }

        foreach (Ip ip in list)
        {
            int c;
            counts.TryGetValue(ip.FullName.ToUpperInvariant(), out c);
            ip.Referenced = (c >= 2) || (ip.CrossRef != "");
        }
        return list;
    }

    // ---------- planning (one plan for all rules) ----------

    private static void BuildPlan(List<Ip> all, List<Rule> rules,
                                  List<RulePlan> plans, List<Pair> pairs, List<string> warnings)
    {
        // placeholders shared between rules without a Targets restriction
        for (int i = 0; i < rules.Count; i++)
            for (int j = i + 1; j < rules.Count; j++)
                if (SameText(rules[i].Placeholder, rules[j].Placeholder) &&
                    (rules[i].Targets.Count == 0 || rules[j].Targets.Count == 0))
                    warnings.Add("Placeholder '" + rules[i].Placeholder + "' is used by line " + rules[i].Line +
                                 " and line " + rules[j].Line + " without a Targets restriction. " +
                                 "Points are assigned in file order, so the later rule only gets what is left.");

        List<string> usedNames = new List<string>();
        List<Ip> usedTargets = new List<Ip>();

        foreach (Rule r in rules)
        {
            RulePlan p = new RulePlan();
            p.R = r;

            foreach (Ip ip in all)
                if (SameText(ip.Page, r.Page)) p.Src.Add(ip);
            p.Src.Sort(delegate(Ip a, Ip b) { return NatCmp(a.Tag, b.Tag); });
            if (p.Src.Count == 0)
                warnings.Add("Line " + r.Line + ": no interruption points found on page '" + r.Page + "' (check the page name).");

            List<string> seenHere = new List<string>();
            foreach (Ip ip in p.Src)
            {
                if (ip.Referenced) continue;
                string key = ip.FullName.ToUpperInvariant();
                if (usedNames.Contains(key) || seenHere.Contains(key)) continue;
                seenHere.Add(key);
                p.Free.Add(ip);
            }

            string plant = PlantOf(r.Page);
            foreach (Ip ip in all)
            {
                if (!SameText(ip.Tag, r.Placeholder)) continue;
                if (ip.Plant != "" && plant != "" && !SameText(ip.Plant, plant)) continue;
                if (SameText(ip.Page, r.Page)) continue;
                if (!TargetPageOk(r, ip)) continue;
                if (usedTargets.Contains(ip)) continue;
                p.Targets.Add(ip);
            }
            p.Targets.Sort(delegate(Ip a, Ip b)
            {
                int c = NatCmp(a.Page, b.Page);
                if (c != 0) return c;
                c = a.Y.CompareTo(b.Y);
                if (c != 0) return c;
                return a.X.CompareTo(b.X);
            });

            p.Pairs = Math.Min(p.Free.Count, p.Targets.Count);
            for (int k = 0; k < p.Pairs; k++)
            {
                Pair pr = new Pair();
                pr.Target = p.Targets[k];
                pr.Free = p.Free[k];
                pairs.Add(pr);
                usedTargets.Add(p.Targets[k]);
                usedNames.Add(p.Free[k].FullName.ToUpperInvariant());
            }
            plans.Add(p);
        }
    }

    private static string BuildReport(int total, List<RulePlan> plans, List<Pair> pairs, List<string> warnings)
    {
        StringBuilder sb = new StringBuilder();
        sb.AppendLine("Config: " + ConfigFile + "   Interruption points in project: " + total);
        sb.AppendLine("Rules: " + plans.Count + "   Planned renames: " + pairs.Count);
        foreach (string w in warnings) sb.AppendLine("WARNING: " + w);

        foreach (RulePlan p in plans)
        {
            sb.AppendLine();
            sb.AppendLine("Rule (line " + p.R.Line + "): page " + p.R.Page + "   placeholder " + p.R.Placeholder +
                          (p.R.Targets.Count > 0 ? "   targets " + string.Join(", ", p.R.Targets.ToArray()) : ""));
            sb.AppendLine("  Points on source page: " + p.Src.Count + "   free: " + p.Free.Count +
                          "   placeholders found: " + p.Targets.Count);
            foreach (Ip s in p.Src)
                sb.AppendLine("    source " + s.FullName + "  xref='" + s.CrossRef + "'  " +
                              (s.Referenced ? "ALREADY cross-referenced" : "FREE"));
            for (int k = 0; k < p.Pairs; k++)
                sb.AppendLine("    " + p.Targets[k].Page + "  " + p.Targets[k].FullName + "  ->  " + p.Free[k].FullName);
            if (p.Targets.Count > p.Free.Count)
                sb.AppendLine("    NOT ENOUGH FREE NAMES: " + (p.Targets.Count - p.Free.Count) + " placeholder(s) left over");
            else if (p.Free.Count > p.Targets.Count)
                sb.AppendLine("    Free names left unused: " + (p.Free.Count - p.Targets.Count));
        }
        return sb.ToString();
    }

    private static void Show(string report)
    {
        File.WriteAllText(ReportFile, report);
        string shown = report;
        if (shown.Length > 1800) shown = shown.Substring(0, 1800) + "\n... (full report: " + ReportFile + ")";
        MessageBox.Show(shown);
    }

    // ---------- actions ----------

    [DeclareAction("PreviewInterruptionLinks")]
    public void PreviewInterruptionLinks()
    {
        try
        {
            List<string> errors = new List<string>();
            List<Rule> rules = ParseConfig(errors);
            if (errors.Count > 0)
            {
                MessageBox.Show("Config problems:\n" + string.Join("\n", errors.ToArray()));
                return;
            }

            Assembly he = Assembly.Load("Eplan.EplApi.HEServicesu");
            Assembly dm = Assembly.Load("Eplan.EplApi.DataModelu");
            List<Ip> all = LoadAll(he, dm, false);

            List<RulePlan> plans = new List<RulePlan>();
            List<Pair> pairs = new List<Pair>();
            List<string> warnings = new List<string>();
            BuildPlan(all, rules, plans, pairs, warnings);

            Show("PREVIEW ONLY - nothing was changed.\n" + BuildReport(all.Count, plans, pairs, warnings));
        }
        catch (Exception ex)
        {
            MessageBox.Show("ERROR: " + ex.ToString());
        }
    }

    [DeclareAction("ConnectAllInterruptionPoints")]
    public void ConnectAllInterruptionPoints()
    {
        object sp = null;
        try
        {
            List<string> errors = new List<string>();
            List<Rule> rules = ParseConfig(errors);
            if (errors.Count > 0)
            {
                MessageBox.Show("Config problems (nothing changed):\n" + string.Join("\n", errors.ToArray()));
                return;
            }

            Assembly he = Assembly.Load("Eplan.EplApi.HEServicesu");
            Assembly dm = Assembly.Load("Eplan.EplApi.DataModelu");

            Type spType = FindType("SafetyPoint", dm, he);
            if (spType == null) { MessageBox.Show("SafetyPoint type not found."); return; }
            MethodInfo create = null;
            foreach (MethodInfo m in spType.GetMethods(BindingFlags.Public | BindingFlags.Static))
                if (m.Name == "Create" && m.GetParameters().Length == 0) create = m;
            if (create == null) { MessageBox.Show("SafetyPoint.Create not found."); return; }

            // SafetyPoint first, then load with locking on
            sp = create.Invoke(null, null);

            List<Ip> all = LoadAll(he, dm, true);
            List<RulePlan> plans = new List<RulePlan>();
            List<Pair> pairs = new List<Pair>();
            List<string> warnings = new List<string>();
            BuildPlan(all, rules, plans, pairs, warnings);

            string report = BuildReport(all.Count, plans, pairs, warnings);
            File.WriteAllText(ReportFile, report);

            if (pairs.Count == 0)
            {
                Show("NOTHING TO DO.\n" + report);
                return;
            }

            if (AskConfirmation)
            {
                DialogResult dr = MessageBox.Show(
                    "Rename " + pairs.Count + " interruption point(s) for " + plans.Count + " rule(s)?" +
                    (warnings.Count > 0 ? "\n\nThere are " + warnings.Count + " warning(s) - see " + ReportFile : "") +
                    "\n\nPlan: " + ReportFile,
                    "Connect interruption points", MessageBoxButtons.YesNo);
                if (dr != DialogResult.Yes) return;
            }

            StringBuilder log = new StringBuilder();
            bool anyFailure = false;
            int done = 0;

            foreach (Pair pr in pairs)
            {
                Ip t = pr.Target;
                string oldName = t.FullName;
                try
                {
                    Type ft = GetFunctionType(t.Obj);
                    PropertyInfo nameProp = GetPropSafe(ft != null ? ft : t.Obj.GetType(), "Name");
                    if (nameProp == null) throw new Exception("Name property not found");
                    nameProp.SetValue(t.Obj, pr.Free.FullName, null);
                    log.AppendLine(t.Page + "  " + oldName + "  ->  " + GetPV(t.Props, "FUNC_FULLNAME"));
                    done++;
                }
                catch (Exception ex)
                {
                    Exception e = ex;
                    if (ex is TargetInvocationException && ex.InnerException != null) e = ex.InnerException;
                    anyFailure = true;
                    log.AppendLine(t.Page + "  " + oldName + "  FAILED: " + e.GetType().Name + " - " + e.Message);
                }
            }

            if (!anyFailure)
                spType.GetMethod("Commit", Type.EmptyTypes).Invoke(sp, null);

            string result = (anyFailure ? "NOT COMMITTED (a rename failed, everything rolled back)\n" : "COMMITTED.\n")
                            + "Renamed " + done + " of " + pairs.Count + ":\n" + log.ToString();
            File.AppendAllText(LogFile, "==== " + DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss") + " ====\r\n" + result + "\r\n");
            Show(result);
        }
        catch (Exception ex)
        {
            MessageBox.Show("ERROR: " + ex.ToString());
        }
        finally
        {
            IDisposable d = sp as IDisposable;
            if (d != null) d.Dispose();
        }
    }
}
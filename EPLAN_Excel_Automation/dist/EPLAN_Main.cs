// Automatically generated EPLAN script
using System;
using System.IO;
using System.Collections.Generic;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Windows.Forms;
using Eplan.EplApi.ApplicationFramework;
using Eplan.EplApi.Scripting;
using System.Text;



// ===== Core/ExcelFileSelector.cs =====
namespace EplanExcelAutomation
{
    public static class ExcelFileSelector
    {
        public static string SelectFile()
        {
            using (OpenFileDialog d = new OpenFileDialog())
            {
                d.Title = "Select EPLAN Input Excel File";
                d.Filter = "Excel Workbook (*.xlsx)|*.xlsx";
                d.Multiselect = false;
                return d.ShowDialog() == DialogResult.OK ? d.FileName : null;
            }
        }
    }
}


// ===== Core/ExcelReader.cs =====
namespace EplanExcelAutomation
{


    public static class ExcelReader
    {

        private static object GetItem(object target, string name, object[] args)
        {
            return target.GetType().InvokeMember(
                name,
                BindingFlags.GetProperty |
                BindingFlags.Public |
                BindingFlags.Instance,
                null,
                target,
                args
            );
        }
        public static Dictionary<string, string> ReadProjectInfo(string path)
        {
            if (!File.Exists(path)) throw new FileNotFoundException("Excel file not found.", path);
            object app = null, books = null, book = null, sheets = null, sheet = null;
            object used = null, rows = null;
            var result = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
            try
            {
                Type t = Type.GetTypeFromProgID("Excel.Application");
                if (t == null) throw new Exception("Microsoft Excel is not installed.");
                app = Activator.CreateInstance(t);
                Set(app, "Visible", false); Set(app, "DisplayAlerts", false);
                books = Get(app, "Workbooks");
                object[] args = { path, Type.Missing, true, Type.Missing, Type.Missing,
                    Type.Missing, Type.Missing, Type.Missing, Type.Missing, Type.Missing,
                    Type.Missing, Type.Missing, Type.Missing, Type.Missing, Type.Missing };
                book = Call(books, "Open", args);
                sheets = Get(book, "Worksheets");
                sheet = GetItem(sheets, "Item", new object[] { "Project_Info" });
                used = Get(sheet, "UsedRange"); rows = Get(used, "Rows");
                int first = Convert.ToInt32(Get(used, "Row"));
                int last = first + Convert.ToInt32(Get(rows, "Count")) - 1;
                int header = FindHeaderRow(sheet, first, last);
                if (header == 0) throw new Exception("Field and Value headers were not found in Project_Info.");
                int fieldCol = FindHeaderColumn(sheet, header, "Field");
                int valueCol = FindHeaderColumn(sheet, header, "Value");
                for (int r = header + 1; r <= last; r++)
                {
                    string field = Cell(sheet, r, fieldCol);
                    string value = Cell(sheet, r, valueCol);
                    if (!String.IsNullOrWhiteSpace(field)) result[field.Trim()] = value == null ? "" : value.Trim();
                }
                return result;
            }
            finally
            {
                if (book != null) { try { Call(book, "Close", new object[] { false }); } catch { } }
                if (app != null) { try { Call(app, "Quit", new object[0]); } catch { } }
                Release(rows); Release(used); Release(sheet); Release(sheets);
                Release(book); Release(books); Release(app);
            }
        }

        private static int FindHeaderRow(object sheet, int first, int last)
        {
            for (int r = first; r <= Math.Min(last, first + 19); r++)
                if (FindHeaderColumn(sheet, r, "Field") > 0 && FindHeaderColumn(sheet, r, "Value") > 0) return r;
            return 0;
        }
        private static int FindHeaderColumn(object sheet, int row, string name)
        {
            for (int c = 1; c <= 10; c++)
                if (String.Equals(Cell(sheet, row, c), name, StringComparison.OrdinalIgnoreCase)) return c;
            return 0;
        }
        private static string Cell(object sheet, int row, int col)
        {
            object cells = null, cell = null;
            try
            {
                cells = Get(sheet, "Cells"); cell = Get(cells, "Item", new object[] { row, col });
                object value = Get(cell, "Value2");
                return value == null ? "" : Convert.ToString(value);
            }
            finally { Release(cell); Release(cells); }
        }
        private static object Get(object target, string name, object[] args = null)
        { return target.GetType().InvokeMember(name, BindingFlags.GetProperty, null, target, args); }
        private static void Set(object target, string name, object value)
        { target.GetType().InvokeMember(name, BindingFlags.SetProperty, null, target, new object[] { value }); }
        private static object Call(object target, string name, object[] args)
        { return target.GetType().InvokeMember(name, BindingFlags.InvokeMethod, null, target, args); }
        private static void Release(object value)
        { if (value != null && Marshal.IsComObject(value)) try { Marshal.ReleaseComObject(value); } catch { } }
    }
}


// ===== Core/EplanActionRunner.cs =====
namespace EplanExcelAutomation
{


    public static class EplanActionRunner
    {
        public static void Run(string action, Dictionary<string, string> parameters)
        {
            ActionCallingContext context = new ActionCallingContext();
            if (parameters != null)
                foreach (KeyValuePair<string, string> p in parameters)
                    context.AddParameter(p.Key, p.Value);
            if (!new CommandLineInterpreter().Execute(action, context))
                throw new Exception("EPLAN action failed: " + action);
        }

        public static void SetProjectProperty(string id, string index, string value)
        {
            var p = new Dictionary<string, string>();
            p.Add("PropertyId", id);
            p.Add("PropertyIndex", index);
            p.Add("PropertyValue", value);
            Run("XEsSetProjectPropertyAction", p);
        }
    }
}


// ===== Project/ProjectPropertyMapping.cs =====
namespace EplanExcelAutomation
{
    public class ProjectPropertyMapping
    {
        public string ExcelField { get; private set; }
        public string PropertyId { get; private set; }
        public string PropertyIndex { get; private set; }
        public bool Required { get; private set; }

        public ProjectPropertyMapping(string field, string id, string index, bool required)
        {
            ExcelField = field; PropertyId = id; PropertyIndex = index; Required = required;
        }
    }
}


// ===== Project/ProjectPropertyMapper.cs =====
namespace EplanExcelAutomation
{
    using System.Collections.Generic;
    public static class ProjectPropertyMapper
    {
        public static List<ProjectPropertyMapping> GetMappings()
        {
            return new List<ProjectPropertyMapping>
            {
                new ProjectPropertyMapping("Project_Number", "10014", "0", false),
                new ProjectPropertyMapping("Project_Name", "10011", "0", false),
                new ProjectPropertyMapping("Machine_Number", "10901", "6", false)
            };
        }
    }
}


// ===== Project/ProjectInfoService.cs =====
namespace EplanExcelAutomation
{
    using System;
    using System.Collections.Generic;

    public static class ProjectInfoService
    {
        public static string Update(Dictionary<string, string> data)
        {
            if (data == null) throw new ArgumentNullException("data");
            int updated = 0, skipped = 0;
            var errors = new List<string>();
            foreach (ProjectPropertyMapping m in ProjectPropertyMapper.GetMappings())
            {
                string value;
                if (!data.TryGetValue(m.ExcelField, out value) || String.IsNullOrWhiteSpace(value))
                {
                    skipped++;
                    if (m.Required) errors.Add("Required field is empty: " + m.ExcelField);
                    continue;
                }
                try { EplanActionRunner.SetProjectProperty(m.PropertyId, m.PropertyIndex, value); updated++; }
                catch (Exception ex) { errors.Add(m.ExcelField + ": " + ex.Message); }
            }
            string summary = "Project information update completed.\r\n\r\nUpdated: " + updated + "\r\nSkipped: " + skipped;
            if (errors.Count > 0) throw new Exception(summary + "\r\n\r\nErrors:\r\n" + String.Join("\r\n", errors.ToArray()));
            return summary;
        }
    }
}


// ===== Pages/PageListRecord.cs =====

namespace EplanExcelAutomation
{
    public class PageListRecord
    {
        public int ExcelRow { get; set; }

        public string PageID { get; set; }
        public string PageName { get; set; }
        public string PageDescription { get; set; }
        public string PageType { get; set; }

        public string StructureIdentifier { get; set; }
        public string Location { get; set; }
        public string PageNumber { get; set; }

        public string TemplateID { get; set; }
        public string ParentPageID { get; set; }
        public string CreatePage { get; set; }
        public string Remarks { get; set; }
    }
}


// ===== Pages/PageListReader.cs =====

namespace EplanExcelAutomation
{
    public static class PageListReader
    {
        public static List<PageListRecord> Read(string path)
        {
            object app = null;
            object books = null;
            object book = null;
            object sheets = null;
            object sheet = null;
            object used = null;
            object rows = null;
            object columns = null;

            List<PageListRecord> result =
                new List<PageListRecord>();

            try
            {
                Type excelType =
                    Type.GetTypeFromProgID("Excel.Application");

                if (excelType == null)
                    throw new Exception("Microsoft Excel is not installed.");

                app = Activator.CreateInstance(excelType);

                SetProperty(app, "Visible", false);
                SetProperty(app, "DisplayAlerts", false);

                books = GetProperty(app, "Workbooks");

                object[] openArgs =
                {
                    path,
                    Type.Missing,
                    true,
                    Type.Missing,
                    Type.Missing,
                    Type.Missing,
                    Type.Missing,
                    Type.Missing,
                    Type.Missing,
                    Type.Missing,
                    Type.Missing,
                    Type.Missing,
                    Type.Missing,
                    Type.Missing,
                    Type.Missing
                };

                book = CallMethod(books, "Open", openArgs);

                sheets = GetProperty(book, "Worksheets");

                sheet = GetIndexedProperty(
                    sheets, "Item",
                    new object[] { "Page_List" });

                if (sheet == null)
                    throw new Exception("Page_List worksheet not found.");

                used = GetProperty(sheet, "UsedRange");
                rows = GetProperty(used, "Rows");
                columns = GetProperty(used, "Columns");

                int firstRow =
                    Convert.ToInt32(GetProperty(used, "Row"));

                int firstColumn =
                    Convert.ToInt32(GetProperty(used, "Column"));

                int rowCount =
                    Convert.ToInt32(GetProperty(rows, "Count"));

                int columnCount =
                    Convert.ToInt32(GetProperty(columns, "Count"));

                int lastRow = firstRow + rowCount - 1;
                int lastColumn = firstColumn + columnCount - 1;

                // Locate the header row by searching for Page_ID.
                int headerRow = 0;

                for (int r = firstRow;
                     r <= Math.Min(lastRow, firstRow + 15);
                     r++)
                {
                    for (int c = firstColumn; c <= lastColumn; c++)
                    {
                        string value = CellText(sheet, r, c);

                        if (String.Equals(
                            value, "Page_ID",
                            StringComparison.OrdinalIgnoreCase))
                        {
                            headerRow = r;
                            break;
                        }
                    }

                    if (headerRow != 0)
                        break;
                }

                if (headerRow == 0)
                    throw new Exception(
                        "Page_ID header not found in Page_List.");

                // Build header-to-column mapping.
                Dictionary<string, int> headerMap =
                    new Dictionary<string, int>(
                        StringComparer.OrdinalIgnoreCase);

                for (int c = firstColumn; c <= lastColumn; c++)
                {
                    string header = CellText(sheet, headerRow, c);

                    if (!String.IsNullOrWhiteSpace(header))
                        headerMap[header.Trim()] = c;
                }

                for (int r = headerRow + 1; r <= lastRow; r++)
                {
                    PageListRecord page = new PageListRecord();

                    page.ExcelRow = r;
                    page.PageID = ReadField(sheet, r, headerMap, "Page_ID");
                    page.PageName = ReadField(sheet, r, headerMap, "Page_Name");
                    page.PageDescription = ReadField(sheet, r, headerMap, "Page_Description");
                    page.PageType = ReadField(sheet, r, headerMap, "Page_Type");
                    page.StructureIdentifier = ReadField(sheet, r, headerMap, "Structure_Identifier");
                    page.Location = ReadField(sheet, r, headerMap, "Location");
                    page.PageNumber = ReadField(sheet, r, headerMap, "Page_Number");
                    page.TemplateID = ReadField(sheet, r, headerMap, "Template_ID");
                    page.ParentPageID = ReadField(sheet, r, headerMap, "Parent_Page_ID");
                    page.CreatePage = ReadField(sheet, r, headerMap, "Create_Page (Yes/No)");
                    page.Remarks = ReadField(sheet, r, headerMap, "Remarks");

                    // Ignore completely empty rows.
                    if (!String.IsNullOrWhiteSpace(page.PageID))
                        result.Add(page);
                }

                return result;
            }
            finally
            {
                if (book != null)
                {
                    try
                    {
                        CallMethod(book, "Close",
                            new object[] { false });
                    }
                    catch { }
                }

                if (app != null)
                {
                    try
                    {
                        CallMethod(app, "Quit", new object[0]);
                    }
                    catch { }
                }

                ReleaseCom(columns);
                ReleaseCom(rows);
                ReleaseCom(used);
                ReleaseCom(sheet);
                ReleaseCom(sheets);
                ReleaseCom(book);
                ReleaseCom(books);
                ReleaseCom(app);
            }
        }

        private static string ReadField(
            object sheet,
            int row,
            Dictionary<string, int> headers,
            string field)
        {
            int column;

            if (!headers.TryGetValue(field, out column))
                return "";

            return CellText(sheet, row, column);
        }

        private static string CellText(
            object sheet, int row, int column)
        {
            object cells = null;
            object cell = null;

            try
            {
                cells = GetProperty(sheet, "Cells");

                cell = GetIndexedProperty(
                    cells, "Item",
                    new object[] { row, column });

                object value = GetProperty(cell, "Value2");

                return value == null
                    ? ""
                    : Convert.ToString(value).Trim();
            }
            finally
            {
                ReleaseCom(cell);
                ReleaseCom(cells);
            }
        }

        private static object GetProperty(
            object target, string name)
        {
            return target.GetType().InvokeMember(
                name,
                BindingFlags.GetProperty |
                BindingFlags.Public |
                BindingFlags.Instance,
                null,
                target,
                new object[0]);
        }

        private static object GetIndexedProperty(
            object target, string name, object[] args)
        {
            return target.GetType().InvokeMember(
                name,
                BindingFlags.GetProperty |
                BindingFlags.Public |
                BindingFlags.Instance,
                null,
                target,
                args);
        }

        private static void SetProperty(
            object target, string name, object value)
        {
            target.GetType().InvokeMember(
                name,
                BindingFlags.SetProperty |
                BindingFlags.Public |
                BindingFlags.Instance,
                null,
                target,
                new object[] { value });
        }

        private static object CallMethod(
            object target, string name, object[] args)
        {
            return target.GetType().InvokeMember(
                name,
                BindingFlags.InvokeMethod |
                BindingFlags.Public |
                BindingFlags.Instance,
                null,
                target,
                args);
        }

        private static void ReleaseCom(object obj)
        {
            if (obj != null && Marshal.IsComObject(obj))
            {
                try
                {
                    Marshal.ReleaseComObject(obj);
                }
                catch { }
            }
        }
    }
}


// ===== Pages/PageListService.cs =====

namespace EplanExcelAutomation
{
    public static class PageListService
    {
        public static string Validate(string excelPath)
        {
            List<PageListRecord> pages =
                PageListReader.Read(excelPath);

            List<string> errors = new List<string>();

            HashSet<string> pageIDs =
                new HashSet<string>(
                    StringComparer.OrdinalIgnoreCase);

            int selected = 0;
            int skipped = 0;

            foreach (PageListRecord page in pages)
            {
                string row = "Excel row " + page.ExcelRow + ": ";

                if (String.IsNullOrWhiteSpace(page.PageID))
                {
                    errors.Add(row + "Page_ID is missing.");
                }
                else if (!pageIDs.Add(page.PageID.Trim()))
                {
                    errors.Add(row +
                        "Duplicate Page_ID: " + page.PageID);
                }

                if (String.IsNullOrWhiteSpace(page.PageName))
                    errors.Add(row + "Page_Name is missing.");

                if (String.IsNullOrWhiteSpace(page.PageType))
                    errors.Add(row + "Page_Type is missing.");

                if (String.IsNullOrWhiteSpace(page.StructureIdentifier))
                    errors.Add(row + "Structure_Identifier is missing.");

                if (String.IsNullOrWhiteSpace(page.Location))
                    errors.Add(row + "Location is missing.");

                if (String.IsNullOrWhiteSpace(page.PageNumber))
                    errors.Add(row + "Page_Number is missing.");

                string create = page.CreatePage == null
                    ? ""
                    : page.CreatePage.Trim();

                if (String.Equals(
                    create, "Yes",
                    StringComparison.OrdinalIgnoreCase))
                {
                    selected++;
                }
                else if (String.Equals(
                    create, "No",
                    StringComparison.OrdinalIgnoreCase))
                {
                    skipped++;
                }
                else
                {
                    errors.Add(row +
                        "Create_Page must be Yes or No.");
                }
            }

            StringBuilder report = new StringBuilder();

            report.AppendLine("PAGE LIST VALIDATION");
            report.AppendLine("------------------------------");
            report.AppendLine("Rows read: " + pages.Count);
            report.AppendLine("Pages marked Yes: " + selected);
            report.AppendLine("Pages marked No: " + skipped);

            if (errors.Count == 0)
            {
                report.AppendLine();
                report.AppendLine("VALIDATION PASSED");
                report.AppendLine(
                    "All required page identification fields are available.");
            }
            else
            {
                report.AppendLine();
                report.AppendLine(
                    "VALIDATION FAILED - " + errors.Count + " issue(s)");

                foreach (string error in errors)
                    report.AppendLine("- " + error);
            }

            return report.ToString();
        }
    }
}


// ===== Core/ApiAssemblyChecker.cs =====

namespace EplanExcelAutomation
{
    public static class ApiAssemblyChecker
    {
        public static string InspectPageAPI()
        {
            try
            {
                string dllPath =
                    @"C:\Program Files\Eplan\Platform\2025.0.3\Bin\Eplan.EplApi.DataModelu.dll";

                Assembly assembly = Assembly.LoadFrom(dllPath);

                StringBuilder report = new StringBuilder();

                // Inspect Page class
                Type pageType = assembly.GetType(
                    "Eplan.EplApi.DataModel.Page", true);

                report.AppendLine("===== PAGE CLASS =====");
                report.AppendLine(pageType.FullName);

                report.AppendLine("\n--- Constructors ---");

                foreach (ConstructorInfo c in pageType.GetConstructors())
                {
                    report.AppendLine(c.ToString());
                }

                report.AppendLine("\n--- Create methods ---");

                foreach (MethodInfo m in pageType.GetMethods(
                    BindingFlags.Public |
                    BindingFlags.Instance |
                    BindingFlags.Static))
                {
                    if (m.Name == "Create")
                    {
                        report.AppendLine(m.ToString());
                    }
                }

                // Inspect ProjectManager
                Type managerType = assembly.GetType(
                    "Eplan.EplApi.DataModel.ProjectManager", false);

                report.AppendLine("\n===== PROJECT MANAGER =====");

                if (managerType != null)
                {
                    report.AppendLine(managerType.FullName);

                    foreach (ConstructorInfo c in managerType.GetConstructors())
                        report.AppendLine("Constructor: " + c.ToString());

                    foreach (PropertyInfo p in managerType.GetProperties())
                        report.AppendLine("Property: " + p.ToString());
                }
                else
                {
                    report.AppendLine("ProjectManager type not found.");
                }

                // Inspect other relevant types
                string[] typeNames = new string[]
                {
                    "Eplan.EplApi.DataModel.Project",
                    "Eplan.EplApi.DataModel.DocumentTypeManager",
                    "Eplan.EplApi.DataModel.LockingStep"
                };

                foreach (string typeName in typeNames)
                {
                    Type t = assembly.GetType(typeName, false);

                    report.AppendLine("\n===== " + typeName + " =====");

                    if (t == null)
                    {
                        report.AppendLine("Type not found.");
                        continue;
                    }

                    report.AppendLine("Type found.");

                    foreach (ConstructorInfo c in t.GetConstructors())
                        report.AppendLine("Constructor: " + c.ToString());

                    foreach (PropertyInfo p in t.GetProperties())
                        report.AppendLine("Property: " + p.ToString());

                    foreach (MethodInfo m in t.GetMethods(
                        BindingFlags.Public |
                        BindingFlags.Instance |
                        BindingFlags.Static |
                        BindingFlags.DeclaredOnly))
                    {
                        if (m.Name == "Create" ||
                            m.Name == "Lock" ||
                            m.Name == "Dispose")
                        {
                            report.AppendLine("Method: " + m.ToString());
                        }
                    }
                }

                return report.ToString();
            }
            catch (Exception ex)
            {
                return "API INSPECTION FAILED:\n" + ex.ToString();
            }
        }



        public static string InspectProjectManager()
        {
            try
            {
                Assembly asm = Assembly.LoadFrom(
                    @"C:\Program Files\Eplan\Platform\2025.0.3\Bin\Eplan.EplApi.DataModelu.dll"
                );

                Type managerType = asm.GetType(
                    "Eplan.EplApi.DataModel.ProjectManager"
                );

                object manager = Activator.CreateInstance(managerType);

                StringBuilder sb = new StringBuilder();

                sb.AppendLine("PROJECT MANAGER TEST");

                PropertyInfo lockProperty =
                    managerType.GetProperty("LockProjectByDefault");

                sb.AppendLine(
                    "LockProjectByDefault available: " +
                    (lockProperty != null)
                );

                if (lockProperty != null && lockProperty.CanWrite)
                {
                    lockProperty.SetValue(manager, false, null);
                    sb.AppendLine("LockProjectByDefault set to false.");
                }

                PropertyInfo projectsProperty =
                    managerType.GetProperty("OpenProjects");

                sb.AppendLine(
                    "OpenProjects property available: " +
                    (projectsProperty != null)
                );

                try
                {
                    Array projects = (Array)projectsProperty.GetValue(
                        manager, null
                    );

                    sb.AppendLine("Open projects: " + projects.Length);
                }
                catch (Exception ex)
                {
                    sb.AppendLine("OpenProjects error: " + ex);
                }

                try
                {
                    object currentProject =
                        managerType.GetProperty("CurrentProject")
                        .GetValue(manager, null);

                    sb.AppendLine(
                        "CurrentProject: " +
                        (currentProject == null ? "NULL" : "AVAILABLE")
                    );
                }
                catch (Exception ex)
                {
                    sb.AppendLine("CurrentProject error: " + ex);
                }

                string path = @"C:\Temp\EPLAN_ProjectManager_Test.txt";

                File.WriteAllText(path, sb.ToString());

                return "Test completed: " + path;
            }
            catch (Exception ex)
            {
                return ex.ToString();
            }
        }


        public static string InspectCurrentProject()
        {
            try
            {
                Assembly asm = Assembly.LoadFrom(
                    @"C:\Program Files\Eplan\Platform\2025.0.3\Bin\Eplan.EplApi.DataModelu.dll"
                );

                Type managerType = asm.GetType(
                    "Eplan.EplApi.DataModel.ProjectManager"
                );

                object manager = Activator.CreateInstance(managerType);

                managerType.GetProperty("LockProjectByDefault")
                    .SetValue(manager, false, null);

                object project = managerType.GetProperty("CurrentProject")
                    .GetValue(manager, null);

                if (project == null)
                    return "No current project found.";

                Type projectType = project.GetType();

                StringBuilder sb = new StringBuilder();

                sb.AppendLine("CURRENT PROJECT");
                sb.AppendLine("------------------------");

                string[] properties =
                {
                    "ProjectName",
                    "ProjectFullName",
                    "ProjectDirectoryPath",
                    "IsOpen",
                    "IsLocked",
                    "IsReadOnly"
                };

                foreach (string name in properties)
                {
                    PropertyInfo p = projectType.GetProperty(name);

                    if (p != null)
                    {
                        object value = p.GetValue(project, null);
                        sb.AppendLine(name + ": " + value);
                    }
                }

                Array pages = (Array)projectType.GetProperty("Pages")
                    .GetValue(project, null);

                sb.AppendLine();
                sb.AppendLine("EXISTING PAGES");
                sb.AppendLine("------------------------");
                sb.AppendLine("Page count: " + pages.Length);

                foreach (object page in pages)
                {
                    Type pageType = page.GetType();

                    sb.AppendLine();
                    sb.AppendLine("PAGE");

                    string[] pageProperties =
                    {
                        "Name",
                        "PageName",
                        "FullName",
                        "PageType"
                    };

                    foreach (string name in pageProperties)
                    {
                        PropertyInfo p = pageType.GetProperty(name);

                        if (p != null)
                        {
                            try
                            {
                                sb.AppendLine(
                                    name + ": " + p.GetValue(page, null)
                                );
                            }
                            catch
                            {
                                sb.AppendLine(name + ": <read failed>");
                            }
                        }
                    }
                }

                string path = @"C:\Temp\EPLAN_CurrentProject.txt";

                File.WriteAllText(path, sb.ToString());

                return "Inspection completed: " + path;
            }
            catch (Exception ex)
            {
                return ex.ToString();
            }
        }

        public static string InspectExistingPageProperties()
        {
            try
            {
                Assembly asm = Assembly.LoadFrom(
                    @"C:\Program Files\Eplan\Platform\2025.0.3\Bin\Eplan.EplApi.DataModelu.dll"
                );

                Type managerType = asm.GetType(
                    "Eplan.EplApi.DataModel.ProjectManager"
                );

                object manager = Activator.CreateInstance(managerType);

                managerType.GetProperty("LockProjectByDefault")
                    .SetValue(manager, false, null);

                object project = managerType.GetProperty("CurrentProject")
                    .GetValue(manager, null);

                Array pages = (Array)project.GetType()
                    .GetProperty("Pages")
                    .GetValue(project, null);

                object selectedPage = null;

                foreach (object page in pages)
                {
                    PropertyInfo nameProperty = null;

                    foreach (PropertyInfo p in page.GetType().GetProperties(
                        BindingFlags.Public |
                        BindingFlags.Instance))
                    {
                        if (p.Name == "Name" &&
                            p.GetIndexParameters().Length == 0)
                        {
                            nameProperty = p;
                            break;
                        }
                    }

                    if (nameProperty == null)
                        continue;

                    string name = Convert.ToString(
                        nameProperty.GetValue(page, null)
                    );

                    if (name == "=000+S1/320")
                    {
                        selectedPage = page;
                        break;
                    }
                }

                if (selectedPage == null)
                    return "Test page not found.";

                StringBuilder sb = new StringBuilder();

                sb.AppendLine("SELECTED PAGE: =000+S1/320");

                Type pageType = selectedPage.GetType();

                sb.AppendLine("\nPAGE CLASS: " + pageType.FullName);

                foreach (PropertyInfo p in pageType.GetProperties(
                    BindingFlags.Public |
                    BindingFlags.Instance))
                {
                    sb.AppendLine("PAGE PROPERTY: " + p.Name);
                }

                PropertyInfo propertiesProperty = null;

                foreach (PropertyInfo p in pageType.GetProperties(
                    BindingFlags.Public |
                    BindingFlags.Instance))
                {
                    if (p.Name == "Properties" &&
                        p.GetIndexParameters().Length == 0)
                    {
                        propertiesProperty = p;

                        if (p.PropertyType.FullName ==
                            "Eplan.EplApi.DataModel.PagePropertyList")
                        {
                            break;
                        }
                    }
                }

                if (propertiesProperty == null)
                    return "Page Properties property not found.";

                if (propertiesProperty == null)
                    return "Page Properties property not found.";

                object propertyList =
                    propertiesProperty.GetValue(selectedPage, null);

                Type listType = propertyList.GetType();

                sb.AppendLine("\nPROPERTY LIST: " + listType.FullName);

                foreach (PropertyInfo p in listType.GetProperties(
                    BindingFlags.Public |
                    BindingFlags.Instance))
                {
                    if (p.GetIndexParameters().Length > 0)
                        continue;

                    try
                    {
                        object value = p.GetValue(propertyList, null);

                        if (value == null)
                            continue;

                        string display = value.ToString();

                        MethodInfo displayMethod =
                            value.GetType().GetMethod("GetDisplayString");

                        if (displayMethod != null)
                        {
                            object result = displayMethod.Invoke(
                                value, null
                            );

                            if (result != null)
                                display = result.ToString();
                        }

                        sb.AppendLine(
                            p.Name + " = " + display
                        );
                    }
                    catch
                    {
                        // Ignore properties that cannot be read.
                    }
                }

                string path = @"C:\Temp\EPLAN_ExistingPageProperties.txt";

                File.WriteAllText(path, sb.ToString());

                return "Inspection completed: " + path;
            }
            catch (Exception ex)
            {
                return ex.ToString();
            }
        }


        private static string SafeFormat(object value)
        {
            if (value == null)
                return "";

            Type type = value.GetType();

            // Avoid calling ToString() on EPLAN PropertyValue objects
            if (type.FullName != null &&
                type.FullName.Contains("PropertyValue"))
            {
                return "[PropertyValue - skipped]";
            }

            if (type.IsPrimitive ||
                type.IsEnum ||
                value is string ||
                value is decimal)
            {
                return Convert.ToString(
                    value,
                    System.Globalization.CultureInfo.InvariantCulture
                );
            }

            return "[Object: " + type.FullName + "]";
        }



        public static string InspectPagePropertyIds()
        {
            try
            {
                string dllPath =
                    @"C:\Program Files\Eplan\Platform\2025.0.3\Bin\Eplan.EplApi.DataModelu.dll";

                string outputPath =
                    @"C:\Temp\EPLAN_PageProperty_Mapping.txt";

                System.Text.StringBuilder report =
                    new System.Text.StringBuilder();

                report.AppendLine("EPLAN PAGE PROPERTY ID REPORT");
                report.AppendLine("============================");
                report.AppendLine();

                // 1. Load DataModel assembly
                Assembly asm = Assembly.LoadFrom(dllPath);

                report.AppendLine("Assembly loaded: " + asm.FullName);

                // 2. Initialize ProjectManager
                Type managerType =
                    asm.GetType("Eplan.EplApi.DataModel.ProjectManager");

                object manager = Activator.CreateInstance(managerType);

                PropertyInfo lockProperty =
                    managerType.GetProperty("LockProjectByDefault");

                if (lockProperty != null)
                    lockProperty.SetValue(manager, false, null);

                // 3. Get current project
                object project =
                    managerType.GetProperty("CurrentProject")
                            .GetValue(manager, null);

                if (project == null)
                    throw new Exception("No current EPLAN project found.");

                report.AppendLine("Project: " +
                    project.GetType().GetProperty("ProjectName")
                        .GetValue(project, null));

                // 4. Find target page
                object pages =
                    project.GetType().GetProperty("Pages")
                        .GetValue(project, null);

                object targetPage = null;

                foreach (object page in (System.Collections.IEnumerable)pages)
                {
                    PropertyInfo identifyingName =
                        page.GetType().GetProperty("IdentifyingName");

                    if (identifyingName == null)
                        continue;

                    object pageName =
                        identifyingName.GetValue(page, null);

                    if (pageName != null &&
                        Convert.ToString(pageName) == "=000+S1/320")
                    {
                        targetPage = page;
                        break;
                    }
                }

                if (targetPage == null)
                    throw new Exception("Page =000+S1/320 not found.");

                report.AppendLine("Target page found: =000+S1/320");
                report.AppendLine();

                // 5. Get non-indexed PagePropertyList
                object pagePropertyList = null;

                foreach (PropertyInfo property in
                    targetPage.GetType().GetProperties(
                        BindingFlags.Public | BindingFlags.Instance))
                {
                    if (property.Name != "Properties")
                        continue;

                    if (property.GetIndexParameters().Length > 0)
                        continue;

                    if (property.PropertyType.FullName != null &&
                        property.PropertyType.FullName.Contains("PagePropertyList"))
                    {
                        pagePropertyList =
                            property.GetValue(targetPage, null);

                        break;
                    }
                }

                if (pagePropertyList == null)
                    throw new Exception("PagePropertyList not found.");

                Type listType = pagePropertyList.GetType();

                // 6. Read ExistingIds and ExistingValues
                PropertyInfo idsProperty =
                    listType.GetProperty("ExistingIds");

                PropertyInfo valuesProperty =
                    listType.GetProperty("ExistingValues");

                if (idsProperty == null || valuesProperty == null)
                    throw new Exception(
                        "ExistingIds or ExistingValues property not found.");

                Array existingIds =
                    idsProperty.GetValue(pagePropertyList, null) as Array;

                Array existingValues =
                    valuesProperty.GetValue(pagePropertyList, null) as Array;

                if (existingIds == null)
                    throw new Exception("ExistingIds array is null.");

                report.AppendLine("Existing IDs: " + existingIds.Length);

                report.AppendLine(
                    "Existing Values: " +
                    (existingValues == null ? 0 : existingValues.Length));

                report.AppendLine();
                report.AppendLine("PROPERTY MAPPING");
                report.AppendLine("----------------");

                // 7. Inspect each property ID
                for (int i = 0; i < existingIds.Length; i++)
                {
                    object id = existingIds.GetValue(i);

                    if (id == null)
                        continue;

                    Type idType = id.GetType();

                    string idString = "";
                    string idInt = "";
                    string indexString = "";

                    PropertyInfo asStringProperty =
                        idType.GetProperty("AsString");

                    PropertyInfo asIntProperty =
                        idType.GetProperty("AsInt");

                    PropertyInfo indexProperty =
                        idType.GetProperty("Index");

                    if (asStringProperty != null)
                    {
                        object value =
                            asStringProperty.GetValue(id, null);

                        if (value is string)
                            idString = (string)value;
                    }

                    if (asIntProperty != null)
                    {
                        object value =
                            asIntProperty.GetValue(id, null);

                        if (value != null &&
                            (value is int || value is short ||
                            value is ushort || value is long))
                        {
                            idInt = Convert.ToString(value);
                        }
                    }

                    if (indexProperty != null)
                    {
                        object value =
                            indexProperty.GetValue(id, null);

                        if (value != null &&
                            (value is int || value is short ||
                            value is ushort))
                        {
                            indexString = Convert.ToString(value);
                        }
                    }

                    report.AppendLine();
                    report.AppendLine("Array Index: " + i);
                    report.AppendLine("Property ID: " + idString);
                    report.AppendLine("Numeric ID: " + idInt);
                    report.AppendLine("Property Index: " + indexString);

                    // 8. Inspect PropertyDefinition safely
                    try
                    {
                        PropertyInfo definitionProperty =
                            idType.GetProperty("Definition");

                        if (definitionProperty != null)
                        {
                            object definition =
                                definitionProperty.GetValue(id, null);

                            if (definition != null)
                            {
                                Type definitionType = definition.GetType();

                                report.AppendLine(
                                    "Definition Type: " +
                                    definitionType.FullName);

                                foreach (PropertyInfo defProp in
                                    definitionType.GetProperties(
                                        BindingFlags.Public |
                                        BindingFlags.Instance))
                                {
                                    try
                                    {
                                        if (defProp.GetIndexParameters().Length > 0)
                                            continue;

                                        Type valueType = defProp.PropertyType;

                                        // Only read simple values.
                                        if (valueType != typeof(string) &&
                                            !valueType.IsPrimitive &&
                                            !valueType.IsEnum &&
                                            valueType != typeof(decimal))
                                            continue;

                                        object defValue =
                                            defProp.GetValue(definition, null);

                                        if (defValue == null)
                                            continue;

                                        string formatted =
                                            Convert.ToString(defValue);

                                        if (!string.IsNullOrEmpty(formatted))
                                        {
                                            report.AppendLine(
                                                "  " + defProp.Name +
                                                " = " + formatted);
                                        }
                                    }
                                    catch
                                    {
                                        // Ignore inaccessible properties.
                                    }
                                }
                            }
                        }
                    }
                    catch
                    {
                        report.AppendLine("Definition inspection skipped.");
                    }
                }

                // 9. Save report
                Directory.CreateDirectory(
                    Path.GetDirectoryName(outputPath));

                File.WriteAllText(outputPath, report.ToString());

                return
                    "PAGE PROPERTY INSPECTION SUCCESSFUL\n" +
                    "Properties: " + existingIds.Length + "\n" +
                    "Report: " + outputPath;
            }
            catch (Exception ex)
            {
                return "ERROR:\n" + ex.ToString();
            }
        }



        // public static string InspectPageCreationTypes()
        // {
        //     try
        //     {
        //         string dllPath =
        //             @"C:\Program Files\Eplan\Platform\2025.0.3\Bin\Eplan.EplApi.DataModelu.dll";

        //         StringBuilder report = new StringBuilder();

        //         Assembly asm = Assembly.LoadFrom(dllPath);

        //         report.AppendLine("PAGE CREATION TYPE INSPECTION");
        //         report.AppendLine("============================");

        //         // Inspect DocumentType
        //         Type documentType =
        //             asm.GetType("Eplan.EplApi.DataModel.DocumentType");

        //         if (documentType == null)
        //         {
        //             report.AppendLine("DocumentType type not found.");
        //         }
        //         else
        //         {
        //             report.AppendLine();
        //             report.AppendLine("DOCUMENT TYPE");

        //             report.AppendLine("Full name: " + documentType.FullName);
        //             report.AppendLine("Is Enum: " + documentType.IsEnum);

        //             if (documentType.IsEnum)
        //             {
        //                 foreach (string name in
        //                     Enum.GetNames(documentType))
        //                 {
        //                     object value =
        //                         Enum.Parse(documentType, name);

        //                     report.AppendLine(
        //                         name + " = " +
        //                         Convert.ToInt32(value));
        //                 }
        //             }
        //         }

        //         // Inspect PagePropertyList
        //         Type listType =
        //             asm.GetType(
        //                 "Eplan.EplApi.DataModel.PagePropertyList");

        //         report.AppendLine();
        //         report.AppendLine("PAGE PROPERTY LIST");
        //         report.AppendLine("------------------");

        //         if (listType == null)
        //         {
        //             report.AppendLine("PagePropertyList not found.");
        //         }
        //         else
        //         {
        //             report.AppendLine("Constructors:");

        //             foreach (ConstructorInfo constructor in
        //                 listType.GetConstructors())
        //             {
        //                 report.AppendLine(constructor.ToString());
        //             }

        //             report.AppendLine();
        //             report.AppendLine("Property setter methods:");

        //             foreach (MethodInfo method in
        //                 listType.GetMethods(
        //                     BindingFlags.Public |
        //                     BindingFlags.Instance))
        //             {
        //                 if (method.Name == "set_Property")
        //                 {
        //                     report.AppendLine(method.ToString());
        //                 }
        //             }
        //         }

        //         string outputPath =
        //             @"C:\Temp\EPLAN_PageCreationTypes.txt";

        //         File.WriteAllText(outputPath, report.ToString());

        //         return "INSPECTION SUCCESSFUL\n" + outputPath;
        //     }
        //     catch (Exception ex)
        //     {
        //         return "ERROR:\n" + ex.ToString();
        //     }
        // }



        // public static string InspectPageCreationTypes()
        // {
        //     try
        //     {
        //         string dllPath =
        //             @"C:\Program Files\Eplan\Platform\2025.0.3\Bin\Eplan.EplApi.DataModelu.dll";

        //         Assembly asm = Assembly.LoadFrom(dllPath);

        //         StringBuilder report = new StringBuilder();

        //         report.AppendLine("PAGE.CREATE PARAMETER INSPECTION");
        //         report.AppendLine("================================");

        //         Type pageType =
        //             asm.GetType("Eplan.EplApi.DataModel.Page");

        //         if (pageType == null)
        //             throw new Exception("Page type not found.");

        //         // Inspect Page.Create methods
        //         report.AppendLine();
        //         report.AppendLine("PAGE.CREATE METHODS");
        //         report.AppendLine("-------------------");

        //         foreach (MethodInfo method in pageType.GetMethods(
        //             BindingFlags.Public |
        //             BindingFlags.Instance |
        //             BindingFlags.Static))
        //         {
        //             if (method.Name != "Create")
        //                 continue;

        //             report.AppendLine();
        //             report.AppendLine(method.ToString());

        //             ParameterInfo[] parameters =
        //                 method.GetParameters();

        //             foreach (ParameterInfo parameter in parameters)
        //             {
        //                 Type parameterType = parameter.ParameterType;

        //                 report.AppendLine(
        //                     "Parameter: " + parameter.Name);

        //                 report.AppendLine(
        //                     "Type: " + parameterType.FullName);

        //                 report.AppendLine(
        //                     "Assembly: " +
        //                     parameterType.Assembly.FullName);

        //                 report.AppendLine(
        //                     "Is Enum: " + parameterType.IsEnum);

        //                 if (parameterType.IsEnum)
        //                 {
        //                     report.AppendLine("Enum Values:");

        //                     foreach (string name in
        //                         Enum.GetNames(parameterType))
        //                     {
        //                         object value =
        //                             Enum.Parse(parameterType, name);

        //                         report.AppendLine(
        //                             name + " = " +
        //                             Convert.ToInt32(value));
        //                     }
        //                 }
        //             }
        //         }

        //         // Inspect PropertyValue constructors and Set methods
        //         Type valueType =
        //             asm.GetType(
        //                 "Eplan.EplApi.DataModel.PropertyValue");

        //         report.AppendLine();
        //         report.AppendLine("PROPERTY VALUE");
        //         report.AppendLine("--------------");

        //         if (valueType != null)
        //         {
        //             report.AppendLine("Constructors:");

        //             foreach (ConstructorInfo constructor in
        //                 valueType.GetConstructors())
        //             {
        //                 report.AppendLine(constructor.ToString());
        //             }

        //             report.AppendLine();
        //             report.AppendLine("Set methods:");

        //             foreach (MethodInfo method in
        //                 valueType.GetMethods(
        //                     BindingFlags.Public |
        //                     BindingFlags.Instance))
        //             {
        //                 if (method.Name == "Set")
        //                     report.AppendLine(method.ToString());
        //             }
        //         }

        //         string outputPath =
        //             @"C:\Temp\EPLAN_PageCreateParameters.txt";

        //         File.WriteAllText(outputPath, report.ToString());

        //         return "INSPECTION SUCCESSFUL\n" + outputPath;
        //     }
        //     catch (Exception ex)
        //     {
        //         return "ERROR:\n" + ex.ToString();
        //     }
        // }



        public static string TestPagePropertyList()
        {
            string path = @"C:\Temp\EPLAN_PagePropertyList_Test.txt";
            StringBuilder log = new StringBuilder();

            Action<string> WriteLog = delegate(string message)
            {
                log.AppendLine(message);
                File.WriteAllText(path, log.ToString());
            };

            try
            {
                Assembly asm = Assembly.LoadFrom(
                    @"C:\Program Files\Eplan\Platform\2025.0.3\Bin\Eplan.EplApi.DataModelu.dll"
                );

                WriteLog("1. Assembly loaded");

                Type managerType = asm.GetType(
                    "Eplan.EplApi.DataModel.ProjectManager");

                object manager = Activator.CreateInstance(managerType);

                managerType.GetProperty("LockProjectByDefault")
                    .SetValue(manager, false, null);

                object project = managerType.GetProperty("CurrentProject")
                    .GetValue(manager, null);

                WriteLog("2. Active project retrieved");

                Type pageType = asm.GetType(
                    "Eplan.EplApi.DataModel.Page");

                System.Collections.IEnumerable pages =
                    (System.Collections.IEnumerable)
                    project.GetType().GetProperty("Pages").GetValue(project, null);

                object targetPage = null;

                foreach (object page in pages)
                {
                    string identifyingName = Convert.ToString(
                        pageType.GetProperty("Name")
                            .GetValue(page, null));

                    string displayedName = Convert.ToString(
                        pageType.GetProperty("Name")
                            .GetValue(page, null));

                    WriteLog("Page Name: [" + identifyingName + "]");

                    WriteLog("Found page: [" + identifyingName + "]");

                    if (identifyingName.Contains("+S1/001"))
                    {
                        targetPage = page;
                        WriteLog("EXACT TARGET FOUND: " + identifyingName);
                        break;
                    }
                }

                if (targetPage == null)
                    throw new Exception("Page containing number 001 not found.");

                WriteLog("3. Target page found");

                Type listType = asm.GetType(
                    "Eplan.EplApi.DataModel.PagePropertyList");

                object propertyList = Activator.CreateInstance(
                    listType, new object[] { targetPage });

                WriteLog("4. PagePropertyList created for actual page");

                Type idType = asm.GetType(
                    "Eplan.EplApi.DataModel.AnyPropertyId");

                Type valueType = asm.GetType(
                    "Eplan.EplApi.DataModel.PropertyValue");

                MethodInfo setId = idType.GetMethod("SetPropertyId");

                MethodInfo getter = listType.GetMethod(
                    "get_Property",
                    new Type[] { idType, typeof(int) });

                MethodInfo getDisplay = valueType.GetMethod(
                    "GetDisplayString",
                    Type.EmptyTypes);

                int[] ids = { 1100, 1200, 11012, 11009, 19022, 19023 };

                foreach (int id in ids)
                {
                    try
                    {
                        object propertyId = Activator.CreateInstance(idType);
                        setId.Invoke(propertyId, new object[] { id });

                        object value = getter.Invoke(
                            propertyList,
                            new object[] { propertyId, 0 });

                        string display = value == null
                            ? "<null>"
                            : Convert.ToString(
                                getDisplay.Invoke(value, null));

                        WriteLog("Property ID " + id + " = " + display);
                    }
                    catch (Exception ex)
                    {
                        WriteLog("Property ID " + id +
                            " ERROR: " + ex.GetBaseException().Message);
                    }
                }

                WriteLog("5. TEST COMPLETED");
            }
            catch (Exception ex)
            {
                WriteLog("ERROR: " + ex.GetBaseException().ToString());
            }

            return "Diagnostic completed. Check E:\\Temp\\EPLAN_PagePropertyList_Test.txt";
        }


        // public static string TestPageCreation()
        // {
        //     string logPath = @"C:\Temp\EPLAN_PageCreation_Test.txt";
        //     StringBuilder log = new StringBuilder();

        //     Action<string> WriteLog = delegate(string message)
        //     {
        //         log.AppendLine(message);
        //         File.WriteAllText(logPath, log.ToString());
        //     };

        //     try
        //     {
        //         // STEP 1: Load assembly
        //         Assembly asm = Assembly.LoadFrom(
        //             @"C:\Program Files\Eplan\Platform\2025.0.3\Bin\Eplan.EplApi.DataModelu.dll"
        //         );

        //         WriteLog("1. Assembly loaded SUCCESS");

        //         // STEP 2: Initialize ProjectManager
        //         Type managerType = asm.GetType(
        //             "Eplan.EplApi.DataModel.ProjectManager"
        //         );

        //         object manager = Activator.CreateInstance(managerType);

        //         managerType.GetProperty("LockProjectByDefault")
        //             .SetValue(manager, false, null);

        //         WriteLog("2. ProjectManager initialized SUCCESS");

        //         // STEP 3: Get current project
        //         object project = managerType.GetProperty("CurrentProject")
        //             .GetValue(manager, null);

        //         if (project == null)
        //             throw new Exception("No active EPLAN project found.");

        //         WriteLog("3. Current project retrieved SUCCESS");

        //         // STEP 4: Get project name
        //         Type projectType = project.GetType();

        //         string projectName = Convert.ToString(
        //             projectType.GetProperty("ProjectName")
        //                 .GetValue(project, null)
        //         );

        //         WriteLog("4. Active project: " + projectName);

        //         // STEP 5: Create PagePropertyList
        //         Type listType = asm.GetType(
        //             "Eplan.EplApi.DataModel.PagePropertyList"
        //         );

        //         object propertyList = Activator.CreateInstance(listType);

        //         WriteLog("5. PagePropertyList created SUCCESS");

        //         // STEP 6: Create AnyPropertyId
        //         Type idType = asm.GetType(
        //             "Eplan.EplApi.DataModel.AnyPropertyId"
        //         );

        //         object propertyId = Activator.CreateInstance(idType);

        //         idType.GetMethod("SetPropertyId")
        //             .Invoke(propertyId, new object[] { 11000 });

        //         WriteLog("6. Page name PropertyId assigned SUCCESS");

        //         // STEP 7: Create PropertyValue
        //         Type valueType = asm.GetType(
        //             "Eplan.EplApi.DataModel.PropertyValue"
        //         );

        //         object propertyValue = Activator.CreateInstance(valueType);

        //         valueType.GetMethod(
        //             "Set",
        //             new Type[] { typeof(string) }
        //         ).Invoke(
        //             propertyValue,
        //             new object[] { "=000+S1/100" }
        //         );

        //         WriteLog("7. Page name value assigned SUCCESS");

        //         // STEP 8: Assign property to PagePropertyList
        //         MethodInfo setter = listType.GetMethod(
        //             "set_Property",
        //             new Type[] { idType, valueType }
        //         );

        //         setter.Invoke(
        //             propertyList,
        //             new object[] { propertyId, propertyValue }
        //         );

        //         WriteLog("8. PagePropertyList populated SUCCESS");

        //         // STEP 9: Get DocumentType enum
        //         Type documentType = asm.GetType(
        //             "Eplan.EplApi.DataModel.DocumentTypeManager+DocumentType"
        //         );

        //         object circuitType = Enum.Parse(
        //             documentType,
        //             "Circuit"
        //         );

        //         WriteLog("9. DocumentType.Circuit selected SUCCESS");

        //         // STEP 10: Create Page object
        //         Type pageType = asm.GetType(
        //             "Eplan.EplApi.DataModel.Page"
        //         );

        //         object page = Activator.CreateInstance(pageType);

        //         WriteLog("10. Page object created SUCCESS");

        //         // STEP 11: Find Page.Create(Project, DocumentType, PagePropertyList)
        //         MethodInfo createMethod = pageType.GetMethod(
        //             "Create",
        //             new Type[] {
        //                 projectType,
        //                 documentType,
        //                 listType
        //             }
        //         );

        //         if (createMethod == null)
        //             throw new Exception("Required Page.Create method not found.");

        //         WriteLog("11. Page.Create method found SUCCESS");

        //         // STEP 12: Create page
        //         createMethod.Invoke(
        //             page,
        //             new object[] {
        //                 project,
        //                 circuitType,
        //                 propertyList
        //             }
        //         );

        //         WriteLog("12. Page.Create invoked SUCCESS");

        //         // STEP 13: Read created page name
        //         object createdName = pageType.GetProperty("Name")
        //             .GetValue(page, null);

        //         WriteLog("13. Created page name: " +
        //             Convert.ToString(createdName));

        //         WriteLog("--------------------------------");
        //         WriteLog("PAGE CREATION TEST PASSED");

        //     }
        //     catch (Exception ex)
        //     {
        //         WriteLog("PAGE CREATION TEST FAILED");
        //         WriteLog(ex.ToString());

        //         if (ex.InnerException != null)
        //         {
        //             WriteLog("INNER EXCEPTION:");
        //             WriteLog(ex.InnerException.ToString());
        //         }
        //     }

        //     return "Test completed. Check E:\\Temp\\EPLAN_PageCreation_Test.txt";
        // }

        public static string InspectStructurePropertyAccess()
        {
            string path = @"C:\Temp\EPLAN_StructurePropertyAccess.txt";
            StringBuilder log = new StringBuilder();

            try
            {
                Assembly asm = Assembly.LoadFrom(
                    @"C:\Program Files\Eplan\Platform\2025.0.3\Bin\Eplan.EplApi.DataModelu.dll"
                );

                Type idType = asm.GetType(
                    "Eplan.EplApi.DataModel.AnyPropertyId"
                );

                int[] ids = { 1100, 1200, 19022, 19023 };

                foreach (int id in ids)
                {
                    log.AppendLine("--------------------------------");
                    log.AppendLine("PROPERTY ID: " + id);

                    try
                    {
                        object propertyId = Activator.CreateInstance(idType);

                        idType.GetMethod("SetPropertyId").Invoke(
                            propertyId,
                            new object[] { id }
                        );

                        object definition = idType.GetProperty("Definition")
                            .GetValue(propertyId, null);

                        if (definition == null)
                        {
                            log.AppendLine("Definition: NULL");
                            continue;
                        }

                        Type definitionType = definition.GetType();

                        string[] propertyNames =
                        {
                            "Name",
                            "IsReadOnly",
                            "IsIndexed",
                            "Type",
                            "PropertyType",
                            "DataType",
                            "MaxIndex"
                        };

                        foreach (string name in propertyNames)
                        {
                            PropertyInfo property =
                                definitionType.GetProperty(name);

                            if (property == null)
                                continue;

                            try
                            {
                                object value = property.GetValue(
                                    definition, null);

                                log.AppendLine(
                                    name + " = " +
                                    (value == null ? "NULL" : value.ToString())
                                );
                            }
                            catch (Exception ex)
                            {
                                log.AppendLine(
                                    name + " = ERROR: " + ex.Message
                                );
                            }
                        }
                    }
                    catch (Exception ex)
                    {
                        log.AppendLine("PROPERTY ERROR: " + ex.ToString());
                    }
                }
            }
            catch (Exception ex)
            {
                log.AppendLine("GENERAL ERROR: " + ex.ToString());
            }

            File.WriteAllText(path, log.ToString());

            return "Inspection completed. Check E:\\Temp\\EPLAN_StructurePropertyAccess.txt";
        }


        public static string InspectPageNameParts()
        {
            StringBuilder log = new StringBuilder();

            try
            {
                Assembly asm = Assembly.LoadFrom(
                    @"C:\Program Files\Eplan\Platform\2025.0.3\Bin\Eplan.EplApi.DataModelu.dll"
                );

                Type pageType = asm.GetType(
                    "Eplan.EplApi.DataModel.Page"
                );

                PropertyInfo namePartsProperty =
                    pageType.GetProperty("NameParts");

                log.AppendLine("NAMEPARTS PROPERTY");
                log.AppendLine("Found: " + (namePartsProperty != null));

                if (namePartsProperty == null)
                    throw new Exception("Page.NameParts not found.");

                Type namePartsType = namePartsProperty.PropertyType;

                log.AppendLine("Type: " + namePartsType.FullName);
                log.AppendLine("CanRead: " + namePartsProperty.CanRead);
                log.AppendLine("CanWrite: " + namePartsProperty.CanWrite);

                log.AppendLine("\nCONSTRUCTORS");

                foreach (ConstructorInfo c in namePartsType.GetConstructors())
                    log.AppendLine(c.ToString());

                log.AppendLine("\nPROPERTIES");

                foreach (PropertyInfo p in namePartsType.GetProperties())
                {
                    log.AppendLine(
                        p.Name +
                        " | Type: " + p.PropertyType.Name +
                        " | Read: " + p.CanRead +
                        " | Write: " + p.CanWrite
                    );
                }

                log.AppendLine("\nMETHODS");

                foreach (MethodInfo m in namePartsType.GetMethods())
                {
                    if (m.DeclaringType == namePartsType)
                        log.AppendLine(m.ToString());
                }
            }
            catch (Exception ex)
            {
                log.AppendLine(ex.ToString());
            }

            File.WriteAllText(
                @"C:\Temp\EPLAN_NameParts_Inspection.txt",
                log.ToString()
            );

            return "Inspection completed.";
        }


        public static string TestPageCreation()
        {
            string logPath = @"C:\Temp\EPLAN_PageCreation_Test.txt";
            StringBuilder log = new StringBuilder();

            Action<string> WriteLog = delegate(string message)
            {
                log.AppendLine(message);
                File.WriteAllText(logPath, log.ToString());
            };

            try
            {
                // STEP 1: Load DataModel assembly
                Assembly asm = Assembly.LoadFrom(
                    @"C:\Program Files\Eplan\Platform\2025.0.3\Bin\Eplan.EplApi.DataModelu.dll"
                );

                WriteLog("1. Assembly loaded SUCCESS");

                // STEP 2: Initialize ProjectManager
                Type managerType = asm.GetType(
                    "Eplan.EplApi.DataModel.ProjectManager"
                );

                object manager = Activator.CreateInstance(managerType);

                managerType.GetProperty("LockProjectByDefault")
                    .SetValue(manager, false, null);

                WriteLog("2. ProjectManager initialized SUCCESS");

                // STEP 3: Get active project
                object project = managerType.GetProperty("CurrentProject")
                    .GetValue(manager, null);

                if (project == null)
                    throw new Exception("No active EPLAN project found.");

                Type projectType = project.GetType();

                string projectName = Convert.ToString(
                    projectType.GetProperty("ProjectName")
                        .GetValue(project, null)
                );

                WriteLog("3. Active project: " + projectName);

                // Safety check: prevent accidental creation in Main_Project
                if (projectName != "EPLAN_PAGE_CREATE_TEST")
                {
                    throw new Exception(
                        "Wrong active project. Open EPLAN_PAGE_CREATE_TEST " +
                        "before running this test. Current project: " +
                        projectName
                    );
                }

                // STEP 4: Create PagePropertyList
                Type listType = asm.GetType(
                    "Eplan.EplApi.DataModel.PagePropertyList"
                );

                object propertyList = Activator.CreateInstance(listType);

                WriteLog("4. PagePropertyList created SUCCESS");

                // STEP 5: Create page name property
                Type idType = asm.GetType(
                    "Eplan.EplApi.DataModel.AnyPropertyId"
                );

                Type valueType = asm.GetType(
                    "Eplan.EplApi.DataModel.PropertyValue"
                );

                object pageNameId = Activator.CreateInstance(idType);

                idType.GetMethod("SetPropertyId").Invoke(
                    pageNameId,
                    new object[] { 11000 }
                );

                object pageNameValue = Activator.CreateInstance(valueType);

                valueType.GetMethod(
                    "Set",
                    new Type[] { typeof(string) }
                ).Invoke(
                    pageNameValue,
                    new object[] { "320" }
                );

                WriteLog("5. Page name prepared: 320");

                // STEP 6: Assign page name to PagePropertyList
                MethodInfo setter = listType.GetMethod(
                    "set_Property",
                    new Type[] { idType, valueType }
                );

                if (setter == null)
                    throw new Exception("PagePropertyList setter not found.");

                setter.Invoke(
                    propertyList,
                    new object[] { pageNameId, pageNameValue }
                );

                WriteLog("6. Page name assigned SUCCESS");

                // STEP 7: Get DocumentType.Circuit
                Type documentType = asm.GetType(
                    "Eplan.EplApi.DataModel.DocumentTypeManager+DocumentType"
                );

                object circuitType = Enum.Parse(
                    documentType,
                    "Circuit"
                );

                WriteLog("7. DocumentType.Circuit selected SUCCESS");

                // STEP 8: Create Page object
                Type pageType = asm.GetType(
                    "Eplan.EplApi.DataModel.Page"
                );

                object page = Activator.CreateInstance(pageType);

                WriteLog("8. Page object created SUCCESS");

                // STEP 9: Find Page.Create method
                MethodInfo createMethod = pageType.GetMethod(
                    "Create",
                    new Type[]
                    {
                        projectType,
                        documentType,
                        listType
                    }
                );

                if (createMethod == null)
                    throw new Exception("Page.Create method not found.");

                WriteLog("9. Page.Create method found SUCCESS");

                // STEP 10: Create page
                createMethod.Invoke(
                    page,
                    new object[]
                    {
                        project,
                        circuitType,
                        propertyList
                    }
                );

                WriteLog("10. Page created SUCCESS");

                // STEP 11: Get NameParts
                PropertyInfo namePartsProperty =
                    pageType.GetProperty("NameParts");

                if (namePartsProperty == null)
                    throw new Exception("Page.NameParts property not found.");

                object nameParts = namePartsProperty.GetValue(page, null);

                WriteLog("11. NameParts retrieved SUCCESS");

                // STEP 12: Prepare NameParts values
                int[] propertyIds =
                {
                    1100,   // DESIGNATION_PLANT
                    1200,   // DESIGNATION_LOCATION
                    11012   // PAGE_COUNTER - verify this ID first
                };

                string[] values =
                {
                    "000",
                    "S1",
                    "320"
                };

                // STEP 13: Assign NameParts
                for (int i = 0; i < propertyIds.Length; i++)
                {
                    object propertyId = Activator.CreateInstance(idType);

                    idType.GetMethod("SetPropertyId").Invoke(
                        propertyId,
                        new object[] { propertyIds[i] }
                    );

                    object propertyValue = Activator.CreateInstance(valueType);

                    valueType.GetMethod(
                        "Set",
                        new Type[] { typeof(string) }
                    ).Invoke(
                        propertyValue,
                        new object[] { values[i] }
                    );

                    setter.Invoke(
                        nameParts,
                        new object[] { propertyId, propertyValue }
                    );

                    WriteLog(
                        "13. Assigned NamePart ID " +
                        propertyIds[i] + " = " + values[i]
                    );
                }

                // STEP 14: Assign NameParts back to Page
                namePartsProperty.SetValue(
                    page,
                    nameParts,
                    null
                );

                WriteLog("14. NameParts assigned back SUCCESS");

                // STEP 15: Read final page identification
                object identifyingName = pageType.GetProperty(
                    "IdentifyingName"
                ).GetValue(page, null);

                WriteLog(
                    "15. Final IdentifyingName: " +
                    Convert.ToString(identifyingName)
                );

                // STEP 16: Read page name
                object finalPageName = pageType.GetProperty(
                    "Name"
                ).GetValue(page, null);

                WriteLog(
                    "16. Final Page Name: " +
                    Convert.ToString(finalPageName)
                );

                WriteLog("--------------------------------");
                WriteLog("PAGE CREATION TEST COMPLETED");

            }
            catch (Exception ex)
            {
                WriteLog("PAGE CREATION TEST FAILED");
                WriteLog(ex.ToString());

                if (ex.InnerException != null)
                {
                    WriteLog("INNER EXCEPTION:");
                    WriteLog(ex.InnerException.ToString());
                }
            }

            return "Test completed. Check E:\\Temp\\EPLAN_PageCreation_Test.txt";
        }


        public static string InspectMultiLangString()
        {
            try
            {
                Assembly asm = Assembly.LoadFrom(
                    @"C:\Program Files\Eplan\Platform\2025.0.3\Bin\Eplan.EplApi.DataModelu.dll"
                );

                Type type = null;

                foreach (Assembly loadedAsm in AppDomain.CurrentDomain.GetAssemblies())
                {
                    type = loadedAsm.GetType(
                        "Eplan.EplApi.Base.MultiLangString",
                        false
                    );

                    if (type != null)
                        break;
                }

                if (type == null)
                    return "MultiLangString type not found.";

                StringBuilder sb = new StringBuilder();

                sb.AppendLine("MULTILANGSTRING INSPECTION");
                sb.AppendLine("Type: " + type.FullName);

                sb.AppendLine("\nCONSTRUCTORS:");

                foreach (ConstructorInfo c in type.GetConstructors())
                    sb.AppendLine(c.ToString());

                sb.AppendLine("\nMETHODS:");

                foreach (MethodInfo m in type.GetMethods(
                    BindingFlags.Public |
                    BindingFlags.Instance |
                    BindingFlags.Static |
                    BindingFlags.DeclaredOnly))
                {
                    sb.AppendLine(m.ToString());
                }

                return sb.ToString();
            }
            catch (Exception ex)
            {
                return ex.ToString();
            }
        }

        public static string InspectPropertyValueSet()
        {
            try
            {
                Assembly asm = Assembly.LoadFrom(
                    @"C:\Program Files\Eplan\Platform\2025.0.3\Bin\Eplan.EplApi.DataModelu.dll"
                );

                Type type = asm.GetType(
                    "Eplan.EplApi.DataModel.PropertyValue"
                );

                StringBuilder sb = new StringBuilder();

                sb.AppendLine("PROPERTYVALUE SET OVERLOADS");

                foreach (MethodInfo method in type.GetMethods())
                {
                    if (method.Name == "Set")
                        sb.AppendLine(method.ToString());
                }

                return sb.ToString();
            }
            catch (Exception ex)
            {
                return ex.ToString();
            }
        }

        public static string InspectMultiLangLanguageType()
        {
            try
            {
                Assembly.LoadFrom(
                    @"C:\Program Files\Eplan\Platform\2025.0.3\Bin\Eplan.EplApi.DataModelu.dll"
                );

                Type multiLangType = null;

                foreach (Assembly a in AppDomain.CurrentDomain.GetAssemblies())
                {
                    multiLangType = a.GetType(
                        "Eplan.EplApi.Base.MultiLangString",
                        false
                    );

                    if (multiLangType != null)
                        break;
                }

                if (multiLangType == null)
                    return "MultiLangString type not found.";

                StringBuilder sb = new StringBuilder();

                sb.AppendLine("LANGUAGE TYPE INSPECTION");
                sb.AppendLine("==============================");

                MethodInfo addString = multiLangType.GetMethod("AddString");

                if (addString == null)
                    return "AddString method not found.";

                ParameterInfo[] parameters =
                    addString.GetParameters();

                foreach (ParameterInfo parameter in parameters)
                {
                    Type parameterType = parameter.ParameterType;

                    sb.AppendLine();
                    sb.AppendLine("Parameter: " + parameter.Name);
                    sb.AppendLine("Type FullName: " + parameterType.FullName);
                    sb.AppendLine("Assembly: " +
                        parameterType.Assembly.FullName);
                    sb.AppendLine("Is Enum: " + parameterType.IsEnum);

                    if (parameterType.IsEnum)
                    {
                        sb.AppendLine("Enum Values:");

                        foreach (string name in
                            Enum.GetNames(parameterType))
                        {
                            sb.AppendLine("  " + name);
                        }
                    }
                }

                return sb.ToString();
            }
            catch (Exception ex)
            {
                return ex.ToString();
            }
        }


        public static string InspectCreatedPageDescription()
        {
            try
            {
                Assembly asm = Assembly.LoadFrom(
                    @"C:\Program Files\Eplan\Platform\2025.0.3\Bin\Eplan.EplApi.DataModelu.dll"
                );

                Type managerType = asm.GetType(
                    "Eplan.EplApi.DataModel.ProjectManager");

                object manager = Activator.CreateInstance(managerType);

                managerType.GetProperty("LockProjectByDefault")
                    .SetValue(manager, false, null);

                object project = managerType.GetProperty("CurrentProject")
                    .GetValue(manager, null);

                Type pagePropertyListType = asm.GetType(
                    "Eplan.EplApi.DataModel.PagePropertyList");

                Type anyPropertyIdType = asm.GetType(
                    "Eplan.EplApi.DataModel.AnyPropertyId");

                PropertyInfo pagesProperty =
                    project.GetType().GetProperty("Pages");

                object pages = pagesProperty.GetValue(project, null);

                StringBuilder sb = new StringBuilder();

                sb.AppendLine("PAGE DESCRIPTION READBACK");
                sb.AppendLine("==============================");

                foreach (object page in
                    (System.Collections.IEnumerable)pages)
                {
                    string identifyingName = Convert.ToString(
                        page.GetType().GetProperty("IdentifyingName")
                            .GetValue(page, null));

                    if (identifyingName != "=000+S1/005")
                        continue;

                    sb.AppendLine("Page: " + identifyingName);

                    object pagePropertyList =
                        Activator.CreateInstance(
                            pagePropertyListType,
                            new object[] { page });

                    object propertyId =
                        Activator.CreateInstance(anyPropertyIdType);

                    anyPropertyIdType.GetMethod("SetPropertyId")
                        .Invoke(propertyId, new object[] { 11011 });

                    MethodInfo getProperty =
                        pagePropertyListType.GetMethod(
                            "get_Property",
                            new Type[] { anyPropertyIdType });

                    if (getProperty == null)
                        throw new Exception("get_Property method not found.");

                    object value = getProperty.Invoke(
                        pagePropertyList,
                        new object[] { propertyId });

                    sb.AppendLine("Property ID: 11011");

                    if (value == null)
                    {
                        sb.AppendLine("Value: NULL");
                    }
                    else
                    {
                        sb.AppendLine(
                            "Display value: " +
                            value.GetType().GetMethod("GetDisplayString")
                                .Invoke(value, null));

                        sb.AppendLine(
                            "PropertyValue type: " + value.GetType().FullName);
                    }

                    return sb.ToString();
                }

                return sb.AppendLine(
                    "Page =000+S1/004 not found.").ToString();
            }
            catch (Exception ex)
            {
                return ex.ToString();
            }
        }




    }
}


// ===== Pages/PageCreationService.cs =====

namespace EplanExcelAutomation
{
    public class PageCreationService
    {
        private const string DataModelPath =
            @"C:\Program Files\Eplan\Platform\2025.0.3\Bin\Eplan.EplApi.DataModelu.dll";

        // private const string ExpectedProject =
        //     "EPLAN_PAGE_CREATE_TEST";

        private const string ReportPath =
            @"C:\Temp\EPLAN_BulkPageCreation_Report.txt";


        public static string CreatePages(string excelPath)
        {
            StringBuilder report = new StringBuilder();

            int created = 0;
            int skipped = 0;
            int failed = 0;

            try
            {
                List<PageListRecord> records =
                    PageListReader.Read(excelPath);

                report.AppendLine("EPLAN BULK PAGE CREATION");
                report.AppendLine("==============================");
                report.AppendLine("Excel rows: " + records.Count);

                // Load DataModel assembly
                Assembly asm = Assembly.LoadFrom(DataModelPath);

                // Initialize ProjectManager
                Type managerType =
                    asm.GetType("Eplan.EplApi.DataModel.ProjectManager");

                object manager =
                    Activator.CreateInstance(managerType);

                managerType.GetProperty("LockProjectByDefault")
                    .SetValue(manager, false, null);

                object project =
                    managerType.GetProperty("CurrentProject")
                    .GetValue(manager, null);

                if (project == null)
                    throw new Exception("No active EPLAN project.");

                string projectName =
                    Convert.ToString(
                        project.GetType().GetProperty("ProjectName")
                        .GetValue(project, null)
                    );

                report.AppendLine("Active project: " + projectName);

                // ========================================
                // DYNAMIC PROJECT SAFETY CHECK FROM EXCEL
                // ========================================

                Dictionary<string, string> projectData =
                    ExcelReader.ReadProjectInfo(excelPath);

                string expectedProject = "";

                if (projectData.ContainsKey("Target_EPLAN_Project"))
                {
                    expectedProject =
                        (projectData["Target_EPLAN_Project"] ?? "").Trim();
                }

                if (String.IsNullOrWhiteSpace(expectedProject))
                {
                    throw new Exception(
                        "Target_EPLAN_Project is missing in Excel Project_Info sheet."
                    );
                }

                if (!String.Equals(
                    projectName,
                    expectedProject,
                    StringComparison.OrdinalIgnoreCase))
                {
                    throw new Exception(
                        "Project safety check failed." +
                        "\nExpected project: " + expectedProject +
                        "\nActive project: " + projectName +
                        "\nNo pages were created."
                    );
                }

                report.AppendLine(
                    "Project safety check: PASSED"
                );

                // Get required DataModel types
                Type pagePropertyListType =
                    asm.GetType(
                        "Eplan.EplApi.DataModel.PagePropertyList");

                Type anyPropertyIdType =
                    asm.GetType(
                        "Eplan.EplApi.DataModel.AnyPropertyId");

                Type propertyValueType =
                    asm.GetType(
                        "Eplan.EplApi.DataModel.PropertyValue");

                Type pageType =
                    asm.GetType(
                        "Eplan.EplApi.DataModel.Page");

                Type documentType =
                    asm.GetType(
                        "Eplan.EplApi.DataModel.DocumentTypeManager+DocumentType");

                if (pagePropertyListType == null ||
                    anyPropertyIdType == null ||
                    propertyValueType == null ||
                    pageType == null ||
                    documentType == null)
                {
                    throw new Exception(
                        "One or more required EPLAN DataModel types were not found."
                    );
                }

                // Reflection methods
                MethodInfo setPropertyIdMethod =
                    anyPropertyIdType.GetMethod("SetPropertyId");

                MethodInfo setStringMethod =
                    propertyValueType.GetMethod(
                        "Set",
                        new Type[] { typeof(string) });

                Type multiLangType =
                    FindLoadedType(
                        "Eplan.EplApi.Base.MultiLangString");

                if (multiLangType == null)
                    throw new Exception("MultiLangString type not found.");

                MethodInfo setMultiLangMethod =
                    propertyValueType.GetMethod(
                        "Set",
                        new Type[] { multiLangType });

                MethodInfo setPropertyMethod =
                    pagePropertyListType.GetMethod(
                        "set_Property",
                        new Type[]
                        {
                            anyPropertyIdType,
                            propertyValueType
                        });

                MethodInfo createMethod =
                    pageType.GetMethod(
                        "Create",
                        new Type[]
                        {
                            project.GetType(),
                            documentType,
                            pagePropertyListType
                        });

                // Some EPLAN versions expose Create with a base Project
                // parameter. Find the compatible overload if necessary.
                if (createMethod == null)
                {
                    foreach (MethodInfo method in pageType.GetMethods())
                    {
                        if (method.Name != "Create")
                            continue;

                        ParameterInfo[] parameters =
                            method.GetParameters();

                        if (parameters.Length == 3 &&
                            parameters[1].ParameterType == documentType &&
                            parameters[2].ParameterType == pagePropertyListType &&
                            parameters[0].ParameterType.IsInstanceOfType(project))
                        {
                            createMethod = method;
                            break;
                        }
                    }
                }

                if (setPropertyIdMethod == null ||
                    setStringMethod == null ||
                    setMultiLangMethod == null ||
                    setPropertyMethod == null ||
                    createMethod == null)
                {
                    throw new Exception(
                        "Required EPLAN reflection method not found."
                    );
                }

                // Process Excel records

                // Process Excel records
                foreach (PageListRecord record in records)
                {
                    if (!String.Equals(
                        (record.CreatePage ?? "").Trim(),
                        "Yes",
                        StringComparison.OrdinalIgnoreCase))
                    {
                        continue;
                    }

                    try
                    {
                        string plant =
                            (record.StructureIdentifier ?? "")
                            .Trim().TrimStart('=');

                        string location =
                            (record.Location ?? "")
                            .Trim().TrimStart('+');

                        string pageNumber =
                            (record.PageNumber ?? "").Trim();

                        string identifyingName =
                            "=" + plant + "+" + location + "/" + pageNumber;

                        // Map Excel Page_Type to EPLAN DocumentType
                        string pageTypeName =
                            (record.PageType ?? "").Trim();

                        object eplanDocumentType;

                        if (String.Equals(
                                pageTypeName,
                                "Schematic multi-line",
                                StringComparison.OrdinalIgnoreCase) ||
                            String.Equals(
                                pageTypeName,
                                "Circuit",
                                StringComparison.OrdinalIgnoreCase))
                        {
                            eplanDocumentType =
                                Enum.Parse(
                                    documentType,
                                    "Circuit",
                                    true);
                        }
                        else
                        {
                            throw new Exception(
                                "Unsupported Page_Type: " + pageTypeName);
                        }

                        // Duplicate check
                        if (PageExists(project, identifyingName))
                        {
                            skipped++;

                            report.AppendLine(
                                "SKIPPED | Excel row " + record.ExcelRow +
                                " | Page_ID: " + record.PageID +
                                " | " + identifyingName
                            );

                            continue;
                        }

                        // Create PagePropertyList
                        object propertyList =
                            Activator.CreateInstance(
                                pagePropertyListType);

                        // -------------------------------------
                        // SET PAGE NAME
                        // Property ID: 11000
                        // -------------------------------------

                        SetStringProperty(
                            propertyList,
                            11000,
                            pageNumber,
                            anyPropertyIdType,
                            propertyValueType,
                            setPropertyIdMethod,
                            setStringMethod,
                            setPropertyMethod
                        );

                        // -------------------------------------
                        // SET PAGE DESCRIPTION
                        // Property ID: 11011
                        // -------------------------------------

                        if (!String.IsNullOrWhiteSpace(record.PageDescription))
                        {
                            object multiLang =
                                CreateMultiLangString(
                                    record.PageDescription,
                                    multiLangType
                                );

                            object descriptionValue =
                                Activator.CreateInstance(propertyValueType);

                            setMultiLangMethod.Invoke(
                                descriptionValue,
                                new object[] { multiLang }
                            );

                            object descriptionPropertyId =
                                Activator.CreateInstance(anyPropertyIdType);

                            setPropertyIdMethod.Invoke(
                                descriptionPropertyId,
                                new object[] { 11011 }
                            );

                            setPropertyMethod.Invoke(
                                propertyList,
                                new object[]
                                {
                                    descriptionPropertyId,
                                    descriptionValue
                                }
                            );
                        }

                        // -------------------------------------
                        // CREATE PAGE
                        // -------------------------------------

                        object page =
                            Activator.CreateInstance(pageType);

                        createMethod.Invoke(
                            page,
                            new object[]
                            {
                                project,
                                eplanDocumentType,
                                propertyList
                            }
                        );

                        // ========================================
                        // UPDATE PAGE DESCRIPTION AFTER CREATION
                        // ========================================

                        if (!String.IsNullOrWhiteSpace(record.PageDescription))
                        {
                            object createdPagePropertyList =
                                Activator.CreateInstance(
                                    pagePropertyListType,
                                    new object[] { page }
                                );

                            object multiLang =
                                CreateMultiLangString(
                                    record.PageDescription,
                                    multiLangType
                                );

                            object descriptionValue =
                                Activator.CreateInstance(propertyValueType);

                            setMultiLangMethod.Invoke(
                                descriptionValue,
                                new object[] { multiLang }
                            );

                            object descriptionPropertyId =
                                Activator.CreateInstance(anyPropertyIdType);

                            setPropertyIdMethod.Invoke(
                                descriptionPropertyId,
                                new object[] { 11011 }
                            );

                            setPropertyMethod.Invoke(
                                createdPagePropertyList,
                                new object[]
                                {
                                    descriptionPropertyId,
                                    descriptionValue
                                }
                            );
                        }

                        // -------------------------------------
                        // SET PAGE NAME PARTS
                        // -------------------------------------

                        PropertyInfo namePartsProperty =
                            pageType.GetProperty("NameParts");

                        object nameParts =
                            namePartsProperty.GetValue(page, null);

                        SetStringProperty(
                            nameParts,
                            1100,
                            plant,
                            anyPropertyIdType,
                            propertyValueType,
                            setPropertyIdMethod,
                            setStringMethod,
                            setPropertyMethod
                        );

                        SetStringProperty(
                            nameParts,
                            1200,
                            location,
                            anyPropertyIdType,
                            propertyValueType,
                            setPropertyIdMethod,
                            setStringMethod,
                            setPropertyMethod
                        );

                        SetStringProperty(
                            nameParts,
                            11012,
                            pageNumber,
                            anyPropertyIdType,
                            propertyValueType,
                            setPropertyIdMethod,
                            setStringMethod,
                            setPropertyMethod
                        );

                        namePartsProperty.SetValue(
                            page,
                            nameParts,
                            null
                        );

                        // -------------------------------------
                        // VERIFY FINAL PAGE IDENTIFICATION
                        // Property ID: 11009
                        // -------------------------------------

                        MethodInfo getPropertyMethod =
                            pagePropertyListType.GetMethod(
                                "get_Property",
                                new Type[]
                                {
                                    anyPropertyIdType,
                                    typeof(int)
                                });

                        if (getPropertyMethod == null)
                        {
                            throw new Exception(
                                "Could not find PagePropertyList.get_Property(AnyPropertyId, Int32).");
                        }

                        object verifyPropertyList =
                            Activator.CreateInstance(
                                pagePropertyListType,
                                new object[] { page });

                        object verifyId =
                            Activator.CreateInstance(anyPropertyIdType);

                        setPropertyIdMethod.Invoke(
                            verifyId,
                            new object[] { 11009 });

                        // IMPORTANT: Getter requires two parameters.
                        object verifyValue =
                            getPropertyMethod.Invoke(
                                verifyPropertyList,
                                new object[] { verifyId, 0 });

                        if (verifyValue == null)
                        {
                            throw new Exception(
                                "PAGE_IDENTNAME property 11009 returned null.");
                        }

                        MethodInfo displayMethod =
                            verifyValue.GetType().GetMethod("GetDisplayString");

                        if (displayMethod == null)
                        {
                            throw new Exception(
                                "GetDisplayString method not found on PropertyValue.");
                        }

                        string actualName =
                            Convert.ToString(
                                displayMethod.Invoke(verifyValue, null));

                        // Clean EPLAN display format
                        actualName = actualName
                            .Replace("??_??@", "")
                            .Trim()
                            .TrimEnd(';');

                        // Verify identification
                        if (!string.Equals(
                            actualName,
                            identifyingName,
                            StringComparison.OrdinalIgnoreCase))
                        {
                            throw new Exception(
                                "Page identification verification failed. Expected: " +
                                identifyingName +
                                " | Actual: " + actualName);
                        }

                        created++;

                        report.AppendLine(
                            "CREATED | Excel row " + record.ExcelRow +
                            " | Page_ID: " + record.PageID +
                            " | " + actualName
                        );
                    }
                    catch (Exception ex)
                    {
                        failed++;

                        Exception actualException = ex;

                        while (actualException.InnerException != null)
                        {
                            actualException = actualException.InnerException;
                        }

                        report.AppendLine(
                            "FAILED | Excel row " + record.ExcelRow +
                            " | Page_ID: " + record.PageID +
                            " | Reason: " + actualException
                        );
                    }
                }



                report.AppendLine();
                report.AppendLine("==============================");
                report.AppendLine("CREATED: " + created);
                report.AppendLine("SKIPPED: " + skipped);
                report.AppendLine("FAILED: " + failed);
                report.AppendLine("==============================");
            }
            catch (Exception ex)
            {
                report.AppendLine();
                report.AppendLine("FATAL ERROR:");
                report.AppendLine(ex.ToString());
            }

            try
            {
                string directory =
                    Path.GetDirectoryName(ReportPath);

                if (!Directory.Exists(directory))
                    Directory.CreateDirectory(directory);

                File.WriteAllText(
                    ReportPath,
                    report.ToString()
                );
            }
            catch
            {
                report.AppendLine(
                    "WARNING: Could not save report file.");
            }

            return report.ToString();
        }


        // =========================================
        // SET STRING PROPERTY
        // =========================================

        private static void SetStringProperty(
            object propertyList,
            int propertyId,
            string value,
            Type anyPropertyIdType,
            Type propertyValueType,
            MethodInfo setPropertyIdMethod,
            MethodInfo setStringMethod,
            MethodInfo setPropertyMethod)
        {
            object id =
                Activator.CreateInstance(anyPropertyIdType);

            setPropertyIdMethod.Invoke(
                id,
                new object[] { propertyId }
            );

            object propertyValue =
                Activator.CreateInstance(propertyValueType);

            setStringMethod.Invoke(
                propertyValue,
                new object[] { value ?? "" }
            );

            setPropertyMethod.Invoke(
                propertyList,
                new object[]
                {
                    id,
                    propertyValue
                }
            );
        }


        // =========================================
        // CREATE MULTILANGSTRING
        // =========================================


        private static object CreateMultiLangString(
            string description,
            Type multiLangType)
        {
            object multiLang =
                Activator.CreateInstance(multiLangType);

            // Correct EPLAN language enum
            Type languageType =
                multiLangType.Assembly.GetType(
                    "Eplan.EplApi.Base.ISOCode+Language",
                    false
                );

            // Search all loaded assemblies if not found
            if (languageType == null)
            {
                foreach (Assembly loadedAsm in
                    AppDomain.CurrentDomain.GetAssemblies())
                {
                    languageType = loadedAsm.GetType(
                        "Eplan.EplApi.Base.ISOCode+Language",
                        false
                    );

                    if (languageType != null)
                        break;
                }
            }

            if (languageType == null)
                throw new Exception(
                    "EPLAN ISOCode.Language type not found."
                );

            // Confirm English US enum value
            object english =
                Enum.Parse(
                    languageType,
                    "L_en_US",
                    true
                );

            // Get AddString method
            MethodInfo addString =
                multiLangType.GetMethod(
                    "AddString",
                    new Type[]
                    {
                        languageType,
                        typeof(string)
                    }
                );

            if (addString == null)
                throw new Exception(
                    "MultiLangString.AddString method not found."
                );

            // Add English description
            addString.Invoke(
                multiLang,
                new object[]
                {
                    english,
                    description ?? ""
                }
            );

            return multiLang;
        }


        // =========================================
        // FIND LOADED TYPE
        // =========================================

        private static Type FindLoadedType(string fullName)
        {
            foreach (Assembly loadedAsm in
                AppDomain.CurrentDomain.GetAssemblies())
            {
                Type type =
                    loadedAsm.GetType(fullName, false);

                if (type != null)
                    return type;
            }

            return null;
        }


        // =========================================
        // CHECK IF PAGE ALREADY EXISTS
        // =========================================

        private static bool PageExists(
            object project,
            string identifyingName)
        {
            PropertyInfo pagesProperty =
                project.GetType().GetProperty("Pages");

            if (pagesProperty == null)
                throw new Exception(
                    "Project.Pages property not found.");

            object pages =
                pagesProperty.GetValue(project, null);

            if (pages == null)
                return false;

            foreach (object existingPage in
                (System.Collections.IEnumerable)pages)
            {
                PropertyInfo nameProperty =
                    existingPage.GetType().GetProperty(
                        "IdentifyingName");

                if (nameProperty == null)
                    continue;

                string existingName =
                    Convert.ToString(
                        nameProperty.GetValue(
                            existingPage,
                            null
                        )
                    );

                if (String.Equals(
                    existingName,
                    identifyingName,
                    StringComparison.OrdinalIgnoreCase))
                {
                    return true;
                }
            }

            return false;
        }
    }
}


// ===== Main.cs =====


namespace EplanExcelAutomation
{
    public class Main
    {
        [DeclareAction("ProjUpdateInfoFromExcel")]
        public void ProjUpdateInfoFromExcel()
        {
            try
            {
                string excelPath = ExcelFileSelector.SelectFile();

                if (string.IsNullOrEmpty(excelPath))
                    return;

                Dictionary<string, string> projectData =
                    ExcelReader.ReadProjectInfo(excelPath);

                ProjectInfoService.Update(projectData);

                MessageBox.Show(
                    "Project information updated successfully.",
                    "EPLAN Excel Automation",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Information);
            }
            catch (Exception ex)
            {
                MessageBox.Show(
                    ex.ToString(),
                    "EPLAN Automation Error",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Error);
            }
        }


        [DeclareAction("ProjValidatePageListFromExcel")]
        public void ProjValidatePageListFromExcel()
        {
            try
            {
                string excelPath = ExcelFileSelector.SelectFile();

                if (String.IsNullOrEmpty(excelPath))
                    return;

                string report =
                    PageListService.Validate(excelPath);

                MessageBox.Show(
                    report,
                    "EPLAN Page List Validation",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Information);
            }
            catch (Exception ex)
            {
                MessageBox.Show(
                    ex.ToString(),
                    "EPLAN Page List Error",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Error);
            }
        }

        [DeclareAction("TestPageNewAction")]
        public void TestPageNewAction()
        {
            try
            {
                ActionCallingContext context =
                    new ActionCallingContext();

                bool result =
                    new CommandLineInterpreter().Execute(
                        "XPageNewDialogShow",
                        context
                    );

                MessageBox.Show(
                    "Action result: " + result,
                    "Page Creation Test"
                );
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.ToString());
            }
        }




        // [DeclareAction("CheckDataModelAssembly")]
        // public void CheckDataModelAssembly()
        // {
        //     try
        //     {
        //         MessageBox.Show(
        //             ApiAssemblyChecker.CheckDataModel(),
        //             "DataModel Assembly Test",
        //             MessageBoxButtons.OK,
        //             MessageBoxIcon.Information
        //         );
        //     }
        //     catch (Exception ex)
        //     {
        //         MessageBox.Show(ex.ToString());
        //     }
        // }


        [DeclareAction("InspectPageDataModelAPI")]
        public void InspectPageDataModelAPI()
        {
            try
            {
                string report = ApiAssemblyChecker.InspectPageAPI();

                MessageBox.Show(
                    report,
                    "EPLAN DataModel API Inspection",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Information
                );
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.ToString());
            }
        }


        // [DeclareAction("InspectPageProperties")]
        // public void InspectPageProperties()
        // {
        //     try
        //     {
        //         MessageBox.Show("Starting inspection");

        //         string result =
        //             ApiAssemblyChecker.InspectPageProperties();

        //         MessageBox.Show(
        //             result,
        //             "DataModel Inspection"
        //         );
        //     }
        //     catch (Exception ex)
        //     {
        //         MessageBox.Show(ex.ToString());
        //     }
        // }



        [DeclareAction("InspectCurrentProject")]
        public void InspectCurrentProject()
        {
            MessageBox.Show(
                ApiAssemblyChecker.InspectCurrentProject(),
                "Current Project Inspection"
            );
        }

        [DeclareAction("InspectExistingPageProperties")]
        public void InspectExistingPageProperties()
        {
            MessageBox.Show(
                ApiAssemblyChecker.InspectExistingPageProperties(),
                "Page Property Inspection"
            );
        }

        [DeclareAction("InspectPagePropertyIds")]
        public void InspectPagePropertyIds()
        {
            MessageBox.Show(
                ApiAssemblyChecker.InspectPagePropertyIds(),
                "Page Property IDs"
            );
        }

        [DeclareAction("TestPagePropertyList")]
        public void TestPagePropertyList()
        {
            MessageBox.Show(
                ApiAssemblyChecker.TestPagePropertyList(),
                "Page Property List Test"
            );
        }

        [DeclareAction("TestPageCreation")]
        public void TestPageCreation()
        {
            try
            {
                string result = ApiAssemblyChecker.TestPageCreation();

                MessageBox.Show(
                    result,
                    "EPLAN Page Creation Test",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Information
                );
            }
            catch (Exception ex)
            {
                MessageBox.Show(
                    ex.ToString(),
                    "Page Creation Error",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Error
                );
            }
        }


        [DeclareAction("InspectStructurePropertyAccess")]
        public void InspectStructurePropertyAccess()
        {
            MessageBox.Show(
                ApiAssemblyChecker.InspectStructurePropertyAccess(),
                "Structure Property Inspection"
            );
        }

        [DeclareAction("InspectPageNameParts")]
        public void InspectPageNameParts()
        {
            MessageBox.Show(
                ApiAssemblyChecker.InspectPageNameParts(),
                "Page NameParts Inspection"
            );
        }


        [DeclareAction("ProjCreatePagesFromExcel")]
        public void ProjCreatePagesFromExcel()
        {
            try
            {
                string excelPath = ExcelFileSelector.SelectFile();

                if (String.IsNullOrWhiteSpace(excelPath))
                    return;

                // Validate before creating anything
                string validation =
                    PageListService.Validate(excelPath);

                if (!validation.Contains("VALIDATION PASSED"))
                {
                    MessageBox.Show(
                        validation,
                        "Page List Validation",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Warning);

                    return;
                }

                // Create selected pages
                string result =
                    PageCreationService.CreatePages(excelPath);

                MessageBox.Show(
                    result,
                    "EPLAN Bulk Page Creation",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Information);
            }
            catch (Exception ex)
            {
                Exception actualException = ex;

                while (actualException.InnerException != null)
                    actualException = actualException.InnerException;

                MessageBox.Show(
                    "PAGE CREATION ERROR\n\n" +
                    "Exception Type: " +
                    actualException.GetType().FullName +
                    "\n\nMessage:\n" +
                    actualException.Message +
                    "\n\nStack Trace:\n" +
                    actualException.StackTrace,
                    "EPLAN Automation Error",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Error
                );
            }
        }


        [DeclareAction("ProjInspectMultiLangString")]
        public void ProjInspectMultiLangString()
        {
            try
            {
                string result =
                    ApiAssemblyChecker.InspectMultiLangString();

                MessageBox.Show(
                    result,
                    "MultiLangString Inspection",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Information
                );
            }
            catch (Exception ex)
            {
                MessageBox.Show(
                    ex.ToString(),
                    "MultiLangString Inspection Error",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Error
                );
            }
        }


        [DeclareAction("ProjInspectPropertyValueSet")]
        public void ProjInspectPropertyValueSet()
        {
            MessageBox.Show(
                ApiAssemblyChecker.InspectPropertyValueSet(),
                "PropertyValue Set Inspection"
            );
        }

        [DeclareAction("ProjInspectLanguageType")]
        public void ProjInspectLanguageType()
        {
            try
            {
                MessageBox.Show(
                    ApiAssemblyChecker.InspectMultiLangLanguageType(),
                    "EPLAN Language Type Inspection",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Information
                );
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.ToString());
            }
        }

        [DeclareAction("ProjInspectCreatedPageDescription")]
        public void ProjInspectCreatedPageDescription()
        {
            try
            {
                MessageBox.Show(
                    ApiAssemblyChecker.InspectCreatedPageDescription(),
                    "Page Description Readback",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Information
                );
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.ToString());
            }
        }



    }
}



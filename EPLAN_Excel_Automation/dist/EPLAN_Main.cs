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
                    "No page creation has been performed yet.");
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
                    @"E:\Eplan\Platform\2026.0.3\Bin\Eplan.EplApi.DataModelu.dll";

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




        public static string InspectCurrentProject()
        {
            try
            {
                Assembly asm = Assembly.LoadFrom(
                    @"E:\Eplan\Platform\2026.0.3\Bin\Eplan.EplApi.DataModelu.dll"
                );

                StringBuilder sb = new StringBuilder();

                Type managerType = asm.GetType(
                    "Eplan.EplApi.DataModel.ProjectManager"
                );

                object manager = Activator.CreateInstance(managerType);

                PropertyInfo currentProjectProperty =
                    managerType.GetProperty("CurrentProject");

                object project = currentProjectProperty.GetValue(manager, null);

                if (project == null)
                    return "No current project found.";

                Type projectType = project.GetType();

                sb.AppendLine("CURRENT PROJECT");
                sb.AppendLine("------------------------");

                string[] projectProperties =
                {
                    "ProjectName",
                    "ProjectFullName",
                    "ProjectDirectoryPath",
                    "IsOpen",
                    "IsLocked",
                    "IsReadOnly"
                };

                foreach (string name in projectProperties)
                {
                    PropertyInfo p = projectType.GetProperty(name);

                    if (p != null)
                    {
                        object value = p.GetValue(project, null);
                        sb.AppendLine(name + ": " + value);
                    }
                }

                sb.AppendLine();
                sb.AppendLine("EXISTING PAGES");
                sb.AppendLine("------------------------");

                Array pages = (Array)projectType
                    .GetProperty("Pages")
                    .GetValue(project, null);

                sb.AppendLine("Page count: " + pages.Length);

                foreach (object page in pages)
                {
                    sb.AppendLine();

                    Type pageType = page.GetType();

                    sb.AppendLine("Page type: " + pageType.FullName);

                    foreach (PropertyInfo p in pageType.GetProperties(
                        BindingFlags.Public |
                        BindingFlags.Instance))
                    {
                        if (p.Name == "Properties" ||
                            p.Name == "Name" ||
                            p.Name == "PageName")
                        {
                            try
                            {
                                object value = p.GetValue(page, null);
                                sb.AppendLine(p.Name + ": " + value);
                            }
                            catch
                            {
                                sb.AppendLine(p.Name + ": <read failed>");
                            }
                        }
                    }
                }

                string path = @"E:\Temp\EPLAN_CurrentProject.txt";

                File.WriteAllText(path, sb.ToString());

                return "Inspection completed.\n" + path;
            }
            catch (Exception ex)
            {
                return ex.ToString();
            }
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


    }
}



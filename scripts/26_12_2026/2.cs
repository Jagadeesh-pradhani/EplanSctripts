
using System;
using System.Collections.Generic;
using System.IO;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Windows.Forms;

using Eplan.EplApi.ApplicationFramework;
using Eplan.EplApi.Scripting;

namespace EplanExcelAutomation
{
    // ============================================================
    // 1. MAIN ACTION
    // ============================================================

    [DeclareAction("ProjUpdateInfoFromExcel")]
    public class ProjUpdateInfoFromExcel : IEplAction
    {
        public bool Execute(ActionCallingContext context)
        {
            try
            {
                string excelPath = ExcelFileSelector.SelectFile();

                if (string.IsNullOrEmpty(excelPath))
                    return true;

                // Read Excel data
                Dictionary<string, string> projectData =
                    ExcelReader.ReadProjectInfo(excelPath);

                // Update EPLAN project information
                ProjectInfoService.Update(projectData);

                MessageBox.Show(
                    "Project information updated successfully.",
                    "EPLAN Excel Automation",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Information);

                return true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(
                    ex.ToString(),
                    "EPLAN Automation Error",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Error);

                return false;
            }
        }

        public bool OnRegister(ref bool isRegistered)
        {
            isRegistered = true;
            return true;
        }
    }


    // ============================================================
    // 2. EXCEL FILE SELECTOR
    // ============================================================

    public static class ExcelFileSelector
    {
        public static string SelectFile()
        {
            using (OpenFileDialog dialog = new OpenFileDialog())
            {
                dialog.Title = "Select EPLAN Input Excel File";
                dialog.Filter = "Excel Workbook (*.xlsx)|*.xlsx";
                dialog.Multiselect = false;

                if (dialog.ShowDialog() == DialogResult.OK)
                    return dialog.FileName;
            }

            return null;
        }
    }


    // ============================================================
    // 3. EXCEL READER
    // ============================================================

    public static class ExcelReader
    {
        public static Dictionary<string, string> ReadProjectInfo(
            string filePath)
        {
            if (!File.Exists(filePath))
                throw new FileNotFoundException(
                    "Excel file not found.", filePath);

            object excel = null;
            object workbooks = null;
            object workbook = null;
            object worksheets = null;
            object worksheet = null;
            object usedRange = null;
            object rows = null;

            Dictionary<string, string> data =
                new Dictionary<string, string>(
                    StringComparer.OrdinalIgnoreCase);

            try
            {
                Type excelType =
                    Type.GetTypeFromProgID("Excel.Application");

                if (excelType == null)
                    throw new Exception(
                        "Microsoft Excel is not installed.");

                excel = Activator.CreateInstance(excelType);

                SetProperty(excel, "Visible", false);
                SetProperty(excel, "DisplayAlerts", false);

                workbooks = GetProperty(excel, "Workbooks");

                object[] openArgs = new object[]
                {
                    filePath,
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

                workbook = InvokeMethod(
                    workbooks, "Open", openArgs);

                worksheets = GetProperty(workbook, "Worksheets");

                worksheet = InvokeMethod(
                    worksheets,
                    "Item",
                    new object[] { "Project_Info" });

                usedRange = GetProperty(worksheet, "UsedRange");
                rows = GetProperty(usedRange, "Rows");

                int rowCount = Convert.ToInt32(
                    GetProperty(rows, "Count"));

                int firstRow = Convert.ToInt32(
                    GetProperty(usedRange, "Row"));

                int headerRow = FindHeaderRow(
                    worksheet, firstRow, firstRow + rowCount - 1);

                if (headerRow == 0)
                    throw new Exception(
                        "Could not find Field and Value headers " +
                        "in Project_Info worksheet.");

                int fieldColumn = FindHeaderColumn(
                    worksheet, headerRow, "Field");

                int valueColumn = FindHeaderColumn(
                    worksheet, headerRow, "Value");

                int lastRow = firstRow + rowCount - 1;

                for (int row = headerRow + 1;
                     row <= lastRow;
                     row++)
                {
                    string field = GetCell(
                        worksheet, row, fieldColumn);

                    string value = GetCell(
                        worksheet, row, valueColumn);

                    if (!string.IsNullOrWhiteSpace(field))
                    {
                        data[field.Trim()] =
                            value == null ? "" : value.Trim();
                    }
                }

                return data;
            }
            finally
            {
                // Close workbook without saving
                if (workbook != null)
                {
                    try
                    {
                        InvokeMethod(
                            workbook,
                            "Close",
                            new object[] { false });
                    }
                    catch { }
                }

                if (excel != null)
                {
                    try
                    {
                        InvokeMethod(
                            excel, "Quit", new object[0]);
                    }
                    catch { }
                }

                ReleaseCom(rows);
                ReleaseCom(usedRange);
                ReleaseCom(worksheet);
                ReleaseCom(worksheets);
                ReleaseCom(workbook);
                ReleaseCom(workbooks);
                ReleaseCom(excel);
            }
        }


        private static int FindHeaderRow(
            object worksheet, int firstRow, int lastRow)
        {
            for (int row = firstRow; row <= lastRow && row < firstRow + 20; row++)
            {
                int fieldColumn = FindHeaderColumn(
                    worksheet, row, "Field");

                int valueColumn = FindHeaderColumn(
                    worksheet, row, "Value");

                if (fieldColumn > 0 && valueColumn > 0)
                    return row;
            }

            return 0;
        }


        private static int FindHeaderColumn(
            object worksheet, int row, string header)
        {
            // The current template uses columns A to C.
            for (int column = 1; column <= 10; column++)
            {
                string cellValue = GetCell(
                    worksheet, row, column);

                if (string.Equals(
                    cellValue,
                    header,
                    StringComparison.OrdinalIgnoreCase))
                {
                    return column;
                }
            }

            return 0;
        }


        private static string GetCell(
            object worksheet, int row, int column)
        {
            object cells = null;
            object cell = null;

            try
            {
                cells = GetProperty(worksheet, "Cells");

                cell = GetProperty(
                    cells,
                    "Item",
                    new object[] { row, column });

                object value = GetProperty(cell, "Value2");

                return value == null
                    ? ""
                    : Convert.ToString(value);
            }
            finally
            {
                ReleaseCom(cell);
                ReleaseCom(cells);
            }
        }


        private static object GetProperty(
            object target, string property,
            object[] arguments = null)
        {
            return target.GetType().InvokeMember(
                property,
                BindingFlags.GetProperty,
                null,
                target,
                arguments);
        }


        private static void SetProperty(
            object target, string property, object value)
        {
            target.GetType().InvokeMember(
                property,
                BindingFlags.SetProperty,
                null,
                target,
                new object[] { value });
        }


        private static object InvokeMethod(
            object target, string method, object[] arguments)
        {
            return target.GetType().InvokeMember(
                method,
                BindingFlags.InvokeMethod,
                null,
                target,
                arguments);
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


    // ============================================================
    // 4. EPLAN ACTION RUNNER
    // ============================================================

    public static class EplanActionRunner
    {
        public static void Run(
            string actionName,
            Dictionary<string, string> parameters)
        {
            ActionCallingContext context =
                new ActionCallingContext();

            if (parameters != null)
            {
                foreach (KeyValuePair<string, string> item
                    in parameters)
                {
                    context.AddParameter(
                        item.Key, item.Value);
                }
            }

            CommandLineInterpreter interpreter =
                new CommandLineInterpreter();

            bool result = interpreter.Execute(
                actionName, context);

            if (!result)
            {
                throw new Exception(
                    "EPLAN action failed: " + actionName);
            }
        }


        public static void SetProjectProperty(
            string propertySpecification,
            string value)
        {
            string[] parts =
                propertySpecification.Split(':');

            string propertyId = parts[0];
            string propertyIndex =
                parts.Length > 1 ? parts[1] : "0";

            Dictionary<string, string> parameters =
                new Dictionary<string, string>();

            parameters.Add("PropertyId", propertyId);
            parameters.Add("PropertyIndex", propertyIndex);
            parameters.Add("PropertyValue", value);

            Run(
                "XEsSetProjectPropertyAction",
                parameters);
        }
    }


    // ============================================================
    // 5. PROJECT PROPERTY MAPPER
    // ============================================================

    public class ProjectPropertyMapping
    {
        public string ExcelField;
        public string EplanProperty;
        public bool Required;

        public ProjectPropertyMapping(
            string excelField,
            string eplanProperty,
            bool required)
        {
            ExcelField = excelField;
            EplanProperty = eplanProperty;
            Required = required;
        }
    }


    public static class ProjectPropertyMapper
    {
        public static List<ProjectPropertyMapping> GetMappings()
        {
            List<ProjectPropertyMapping> mappings =
                new List<ProjectPropertyMapping>();

            mappings.Add(new ProjectPropertyMapping(
                "Project_Number", "10014", false));

            mappings.Add(new ProjectPropertyMapping(
                "Project_Name", "10011", false));

            mappings.Add(new ProjectPropertyMapping(
                "Machine_Number", "10901:6", false));

            return mappings;
        }
    }


    // ============================================================
    // 6. PROJECT INFORMATION SERVICE
    // ============================================================

    public static class ProjectInfoService
    {
        public static void Update(
            Dictionary<string, string> projectData)
        {
            if (projectData == null)
                throw new ArgumentNullException("projectData");

            List<ProjectPropertyMapping> mappings =
                ProjectPropertyMapper.GetMappings();

            int updated = 0;
            int skipped = 0;

            List<string> errors = new List<string>();

            foreach (ProjectPropertyMapping mapping in mappings)
            {
                string value;

                if (!projectData.TryGetValue(
                    mapping.ExcelField, out value) ||
                    string.IsNullOrWhiteSpace(value))
                {
                    skipped++;

                    if (mapping.Required)
                    {
                        errors.Add(
                            "Required field is empty: " +
                            mapping.ExcelField);
                    }

                    continue;
                }

                try
                {
                    EplanActionRunner.SetProjectProperty(
                        mapping.EplanProperty,
                        value);

                    updated++;
                }
                catch (Exception ex)
                {
                    errors.Add(
                        mapping.ExcelField + ": " + ex.Message);
                }
            }

            if (errors.Count > 0)
            {
                throw new Exception(
                    "Project update completed with errors.\n\n" +
                    "Updated: " + updated +
                    "\nSkipped: " + skipped +
                    "\n\nDetails:\n" +
                    string.Join("\n", errors.ToArray()));
            }

            MessageBox.Show(
                "Project information update completed.\n\n" +
                "Updated properties: " + updated +
                "\nSkipped properties: " + skipped,
                "Update Summary",
                MessageBoxButtons.OK,
                MessageBoxIcon.Information);
        }
    }
}


using System;
using System.Collections.Generic;
using System.IO;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Text;
using System.Windows.Forms;

using Eplan.EplApi.ApplicationFramework;
using Eplan.EplApi.Scripting;

public class ExcelProjectUpdater
{
    // =========================================
    // EPLAN ACTION EXECUTION
    // =========================================

    private static void Run(string action, params string[] kv)
    {
        ActionCallingContext acc = new ActionCallingContext();

        for (int i = 0; i + 1 < kv.Length; i += 2)
            acc.AddParameter(kv[i], kv[i + 1]);

        CommandLineInterpreter cli = new CommandLineInterpreter();

        if (!cli.Execute(action, acc))
            throw new Exception("EPLAN action failed: " + action);
    }

    // =========================================
    // SET PROJECT PROPERTY
    // Format: PropertyID or PropertyID:Index
    // =========================================

    private static void SetProp(string spec, string value)
    {
        string id = spec;
        string index = "0";

        int p = spec.IndexOf(':');

        if (p >= 0)
        {
            id = spec.Substring(0, p);
            index = spec.Substring(p + 1);
        }

        Run(
            "XEsSetProjectPropertyAction",
            "PropertyId", id,
            "PropertyIndex", index,
            "PropertyValue", value
        );
    }

    // =========================================
    // EXCEL COM HELPERS
    // =========================================

    private static object GetProperty(
        object obj,
        string property,
        params object[] args)
    {
        return obj.GetType().InvokeMember(
            property,
            BindingFlags.GetProperty,
            null,
            obj,
            args
        );
    }

    private static object GetCell(
        object worksheet,
        int row,
        int column)
    {
        object cells = null;
        object cell = null;

        try
        {
            cells = GetProperty(worksheet, "Cells");

            cell = GetProperty(
                cells,
                "Item",
                new object[] { row, column }
            );

            return GetProperty(cell, "Value2");
        }
        finally
        {
            ReleaseCom(cell);
            ReleaseCom(cells);
        }
    }

    private static void ReleaseCom(object obj)
    {
        try
        {
            if (obj != null && Marshal.IsComObject(obj))
                Marshal.ReleaseComObject(obj);
        }
        catch { }
    }

    // =========================================
    // READ EXCEL PROJECT INFO
    // =========================================

    private static Dictionary<string, string> ReadExcel(
        string filePath)
    {
        Dictionary<string, string> data =
            new Dictionary<string, string>(
                StringComparer.OrdinalIgnoreCase
            );

        object excel = null;
        object workbooks = null;
        object workbook = null;
        object worksheets = null;
        object worksheet = null;
        object usedRange = null;
        object rows = null;

        try
        {
            Type excelType = Type.GetTypeFromProgID(
                "Excel.Application"
            );

            if (excelType == null)
                throw new Exception(
                    "Microsoft Excel is not installed."
                );

            excel = Activator.CreateInstance(excelType);

            excelType.InvokeMember(
                "Visible",
                BindingFlags.SetProperty,
                null,
                excel,
                new object[] { false }
            );

            excelType.InvokeMember(
                "DisplayAlerts",
                BindingFlags.SetProperty,
                null,
                excel,
                new object[] { false }
            );

            workbooks = GetProperty(excel, "Workbooks");

            workbook = workbooks.GetType().InvokeMember(
                "Open",
                BindingFlags.InvokeMethod,
                null,
                workbooks,
                new object[] { filePath }
            );

            worksheets = GetProperty(workbook, "Worksheets");

            worksheet = GetProperty(
                worksheets,
                "Item",
                new object[] { "Project_Info" }
            );

            usedRange = GetProperty(worksheet, "UsedRange");
            rows = GetProperty(usedRange, "Rows");

            int rowCount = Convert.ToInt32(
                GetProperty(rows, "Count")
            );

            // Row 4 contains headers.
            // Data starts from row 5.

            for (int r = 5; r <= rowCount; r++)
            {
                object keyObj = GetCell(worksheet, r, 1);
                object valObj = GetCell(worksheet, r, 2);

                string key = keyObj == null
                    ? ""
                    : Convert.ToString(keyObj).Trim();

                string value = valObj == null
                    ? ""
                    : Convert.ToString(
                        valObj,
                        System.Globalization.CultureInfo.InvariantCulture
                    ).Trim();

                if (key != "")
                    data[key] = value;
            }

            return data;
        }
        finally
        {
            try
            {
                if (workbook != null)
                {
                    workbook.GetType().InvokeMember(
                        "Close",
                        BindingFlags.InvokeMethod,
                        null,
                        workbook,
                        new object[] { false }
                    );
                }
            }
            catch { }

            try
            {
                if (excel != null)
                {
                    excel.GetType().InvokeMember(
                        "Quit",
                        BindingFlags.InvokeMethod,
                        null,
                        excel,
                        null
                    );
                }
            }
            catch { }

            ReleaseCom(rows);
            ReleaseCom(usedRange);
            ReleaseCom(worksheet);
            ReleaseCom(worksheets);
            ReleaseCom(workbook);
            ReleaseCom(workbooks);
            ReleaseCom(excel);
        }
    }

    // =========================================
    // GET EXCEL VALUE
    // =========================================

    private static string GetValue(
        Dictionary<string, string> data,
        string key)
    {
        string value;

        return data.TryGetValue(key, out value)
            ? value
            : "";
    }

    // =========================================
    // MAIN UPDATE FUNCTION
    // =========================================

    private static string UpdateProject(string excelPath)
    {
        Dictionary<string, string> data =
            ReadExcel(excelPath);

        // Known EPLAN property mappings
        string[,] mapping =
        {
            { "Project_Number", "10014" },
            { "Project_Name", "10011" },
            { "Machine_Number", "10901:6" }
        };

        StringBuilder result = new StringBuilder();

        int updated = 0;
        int skipped = 0;

        for (int i = 0; i < mapping.GetLength(0); i++)
        {
            string field = mapping[i, 0];
            string property = mapping[i, 1];

            string value = GetValue(data, field);

            if (value == "")
            {
                result.AppendLine(
                    field + " : SKIPPED (empty or missing)"
                );

                skipped++;
                continue;
            }

            SetProp(property, value);

            result.AppendLine(
                field + " : UPDATED = " + value
            );

            updated++;
        }

        result.AppendLine();
        result.AppendLine("Total updated: " + updated);
        result.AppendLine("Total skipped: " + skipped);

        return result.ToString();
    }

    // =========================================
    // EPLAN ACTION
    // =========================================

    [DeclareAction("ProjUpdateInfoFromExcel")]
    public void ProjUpdateInfoFromExcel()
    {
        try
        {
            OpenFileDialog dialog = new OpenFileDialog();

            dialog.Title = "Select EPLAN Excel Input File";

            dialog.Filter =
                "Excel Workbook (*.xlsx)|*.xlsx";

            dialog.Multiselect = false;

            if (dialog.ShowDialog() != DialogResult.OK)
                return;

            string result = UpdateProject(dialog.FileName);

            MessageBox.Show(
                "PROJECT INFORMATION UPDATED\n\n" + result,
                "EPLAN Excel Automation",
                MessageBoxButtons.OK,
                MessageBoxIcon.Information
            );
        }
        catch (Exception ex)
        {
            MessageBox.Show(
                "EXCEL PROJECT UPDATE ERROR:\n\n" + ex.Message,
                "EPLAN Automation",
                MessageBoxButtons.OK,
                MessageBoxIcon.Error
            );
        }
    }
}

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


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

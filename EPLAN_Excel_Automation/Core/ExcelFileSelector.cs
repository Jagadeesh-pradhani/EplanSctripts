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

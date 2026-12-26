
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

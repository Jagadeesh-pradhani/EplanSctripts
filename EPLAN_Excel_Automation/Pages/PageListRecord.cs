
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

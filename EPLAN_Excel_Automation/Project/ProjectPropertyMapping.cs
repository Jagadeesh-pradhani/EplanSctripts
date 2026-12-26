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

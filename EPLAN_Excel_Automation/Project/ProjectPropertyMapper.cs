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

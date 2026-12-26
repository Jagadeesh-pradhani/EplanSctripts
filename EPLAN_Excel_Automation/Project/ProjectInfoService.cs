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

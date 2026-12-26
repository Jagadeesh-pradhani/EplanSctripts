
namespace EplanExcelAutomation
{
    public static class PageCreationService
    {
        private const string DataModelPath =
            @"E:\Eplan\Platform\2026.0.3\Bin\Eplan.EplApi.DataModelu.dll";

        private const string ExpectedProject =
            "EPLAN_PAGE_CREATE_TEST";

        private const string ReportPath =
            @"E:\Temp\EPLAN_BulkPageCreation_Report.txt";

        public static string CreatePages(string excelPath)
        {
            StringBuilder report = new StringBuilder();

            int created = 0;
            int skipped = 0;
            int failed = 0;

            try
            {
                // 1. Read Excel records
                List<PageListRecord> pages =
                    PageListReader.Read(excelPath);

                report.AppendLine("EPLAN BULK PAGE CREATION");
                report.AppendLine("==============================");
                report.AppendLine("Excel rows: " + pages.Count);

                // 2. Load EPLAN DataModel
                Assembly asm = Assembly.LoadFrom(DataModelPath);

                Type managerType = asm.GetType(
                    "Eplan.EplApi.DataModel.ProjectManager", true);

                object manager = Activator.CreateInstance(managerType);

                managerType.GetProperty("LockProjectByDefault")
                    .SetValue(manager, false, null);

                object project = managerType.GetProperty("CurrentProject")
                    .GetValue(manager, null);

                if (project == null)
                    throw new Exception("No active EPLAN project found.");

                Type projectType = project.GetType();

                string projectName = Convert.ToString(
                    projectType.GetProperty("ProjectName")
                        .GetValue(project, null));

                report.AppendLine("Active project: " + projectName);

                // Safety check
                if (!String.Equals(
                    projectName,
                    ExpectedProject,
                    StringComparison.OrdinalIgnoreCase))
                {
                    throw new Exception(
                        "Wrong active project. Expected '" +
                        ExpectedProject + "' but found '" +
                        projectName + "'. No pages were created.");
                }

                // 3. Load required EPLAN types
                Type listType = asm.GetType(
                    "Eplan.EplApi.DataModel.PagePropertyList", true);

                Type idType = asm.GetType(
                    "Eplan.EplApi.DataModel.AnyPropertyId", true);

                Type valueType = asm.GetType(
                    "Eplan.EplApi.DataModel.PropertyValue", true);

                Type pageType = asm.GetType(
                    "Eplan.EplApi.DataModel.Page", true);

                Type documentType = asm.GetType(
                    "Eplan.EplApi.DataModel.DocumentTypeManager+DocumentType",
                    true);

                MethodInfo setProperty = listType.GetMethod(
                    "set_Property",
                    new Type[] { idType, valueType });

                MethodInfo createMethod = pageType.GetMethod(
                    "Create",
                    new Type[] { projectType, documentType, listType });

                MethodInfo setPropertyId =
                    idType.GetMethod("SetPropertyId");

                MethodInfo setString =
                    valueType.GetMethod(
                        "Set", new Type[] { typeof(string) });

                PropertyInfo namePartsProperty =
                    pageType.GetProperty("NameParts");

                if (setProperty == null ||
                    createMethod == null ||
                    setPropertyId == null ||
                    setString == null ||
                    namePartsProperty == null)
                {
                    throw new Exception(
                        "One or more required EPLAN API members were not found.");
                }

                // 4. Process selected Excel rows
                foreach (PageListRecord record in pages)
                {
                    if (!String.Equals(
                        (record.CreatePage ?? "").Trim(),
                        "Yes",
                        StringComparison.OrdinalIgnoreCase))
                    {
                        skipped++;
                        continue;
                    }

                    string rowInfo =
                        "Excel row " + record.ExcelRow +
                        " | Page_ID: " + record.PageID;

                    try
                    {
                        // Validate page identification
                        string plant =
                            (record.StructureIdentifier ?? "").Trim();

                        string location =
                            (record.Location ?? "").Trim();

                        string pageNumber =
                            (record.PageNumber ?? "").Trim();

                        if (plant.StartsWith("="))
                            plant = plant.Substring(1);

                        if (location.StartsWith("+"))
                            location = location.Substring(1);

                        if (String.IsNullOrWhiteSpace(plant) ||
                            String.IsNullOrWhiteSpace(location) ||
                            String.IsNullOrWhiteSpace(pageNumber))
                        {
                            throw new Exception(
                                "Plant, Location or Page_Number is empty.");
                        }

                        string identifyingName =
                            "=" + plant + "+" + location + "/" + pageNumber;

                        // Only Circuit pages are supported in this version
                        // Map Excel Page_Type to EPLAN DocumentType
                        string pageTypeName =
                            (record.PageType ?? "").Trim();

                        object eplanDocumentType;

                        if (String.Equals(
                            pageTypeName,
                            "Schematic multi-line",
                            StringComparison.OrdinalIgnoreCase) ||
                            String.Equals(
                            pageTypeName,
                            "Circuit",
                            StringComparison.OrdinalIgnoreCase))
                        {
                            eplanDocumentType =
                                Enum.Parse(documentType, "Circuit", true);
                        }
                        else
                        {
                            throw new Exception(
                                "Unsupported Page_Type: " + pageTypeName);
                        }

                        // Check for duplicate page
                        if (PageExists(
                            project,
                            identifyingName))
                        {
                            skipped++;

                            report.AppendLine(
                                "SKIPPED | " + rowInfo +
                                " | Already exists: " + identifyingName);

                            continue;
                        }

                        // Create PagePropertyList
                        object propertyList =
                            Activator.CreateInstance(listType);

                        // Set initial page name using ID 11000
                        object pageNameId =
                            Activator.CreateInstance(idType);

                        setPropertyId.Invoke(
                            pageNameId, new object[] { 11000 });

                        object pageNameValue =
                            Activator.CreateInstance(valueType);

                        setString.Invoke(
                            pageNameValue, new object[] { pageNumber });

                        setProperty.Invoke(
                            propertyList,
                            new object[] { pageNameId, pageNameValue });

                        // Create Page object
                        object page =
                            Activator.CreateInstance(pageType);

                        // Create the page in EPLAN
                        createMethod.Invoke(
                            page,
                            new object[]
                            {
                                project,
                                eplanDocumentType,
                                propertyList
                            });

                        // Retrieve NameParts
                        object nameParts =
                            namePartsProperty.GetValue(page, null);

                        if (nameParts == null)
                            throw new Exception(
                                "Page.NameParts returned NULL.");

                        // Assign plant, location and page number
                        int[] ids = { 1100, 1200, 11012 };

                        string[] values =
                        {
                            plant,
                            location,
                            pageNumber
                        };

                        for (int i = 0; i < ids.Length; i++)
                        {
                            object propertyId =
                                Activator.CreateInstance(idType);

                            setPropertyId.Invoke(
                                propertyId,
                                new object[] { ids[i] });

                            object propertyValue =
                                Activator.CreateInstance(valueType);

                            setString.Invoke(
                                propertyValue,
                                new object[] { values[i] });

                            setProperty.Invoke(
                                nameParts,
                                new object[]
                                {
                                    propertyId,
                                    propertyValue
                                });
                        }

                        // Assign NameParts back to page
                        namePartsProperty.SetValue(
                            page, nameParts, null);

                        // Verify final identification
                        string finalName = Convert.ToString(
                            pageType.GetProperty("IdentifyingName")
                                .GetValue(page, null));

                        if (!String.Equals(
                            finalName,
                            identifyingName,
                            StringComparison.OrdinalIgnoreCase))
                        {
                            throw new Exception(
                                "Identification mismatch. Expected: " +
                                identifyingName + " | Actual: " +
                                finalName);
                        }

                        created++;

                        report.AppendLine(
                            "CREATED | " + rowInfo +
                            " | " + finalName);
                    }
                    catch (Exception ex)
                    {
                        failed++;

                        report.AppendLine(
                            "FAILED | " + rowInfo);

                        report.AppendLine(
                            "Reason: " + GetErrorMessage(ex));
                    }
                }

                report.AppendLine();
                report.AppendLine("==============================");
                report.AppendLine("CREATED: " + created);
                report.AppendLine("SKIPPED: " + skipped);
                report.AppendLine("FAILED: " + failed);
                report.AppendLine("==============================");
            }
            catch (Exception ex)
            {
                report.AppendLine();
                report.AppendLine("BULK CREATION ABORTED");
                report.AppendLine(GetErrorMessage(ex));
            }

            try
            {
                Directory.CreateDirectory(
                    Path.GetDirectoryName(ReportPath));

                File.WriteAllText(
                    ReportPath,
                    report.ToString());
            }
            catch
            {
                // Report-writing errors should not hide creation results.
            }

            return report.ToString();
        }

        private static bool PageExists(
            object project,
            string identifyingName)
        {
            object pages = project.GetType()
                .GetProperty("Pages")
                .GetValue(project, null);

            System.Collections.IEnumerable collection =
                pages as System.Collections.IEnumerable;

            if (collection == null)
                throw new Exception(
                    "Could not enumerate the current project pages.");

            foreach (object page in collection)
            {
                PropertyInfo property =
                    page.GetType().GetProperty("IdentifyingName");

                if (property == null)
                    continue;

                string existingName = Convert.ToString(
                    property.GetValue(page, null));

                if (String.Equals(
                    existingName,
                    identifyingName,
                    StringComparison.OrdinalIgnoreCase))
                {
                    return true;
                }
            }

            return false;
        }

        private static string GetErrorMessage(Exception ex)
        {
            while (ex.InnerException != null)
                ex = ex.InnerException;

            return ex.ToString();
        }
    }
}


namespace EplanExcelAutomation
{
    public class PageCreationService
    {
        private const string DataModelPath =
            @"E:\Eplan\Platform\2026.0.3\Bin\Eplan.EplApi.DataModelu.dll";

        // private const string ExpectedProject =
        //     "EPLAN_PAGE_CREATE_TEST";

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
                List<PageListRecord> records =
                    PageListReader.Read(excelPath);

                report.AppendLine("EPLAN BULK PAGE CREATION");
                report.AppendLine("==============================");
                report.AppendLine("Excel rows: " + records.Count);

                // Load DataModel assembly
                Assembly asm = Assembly.LoadFrom(DataModelPath);

                // Initialize ProjectManager
                Type managerType =
                    asm.GetType("Eplan.EplApi.DataModel.ProjectManager");

                object manager =
                    Activator.CreateInstance(managerType);

                managerType.GetProperty("LockProjectByDefault")
                    .SetValue(manager, false, null);

                object project =
                    managerType.GetProperty("CurrentProject")
                    .GetValue(manager, null);

                if (project == null)
                    throw new Exception("No active EPLAN project.");

                string projectName =
                    Convert.ToString(
                        project.GetType().GetProperty("ProjectName")
                        .GetValue(project, null)
                    );

                report.AppendLine("Active project: " + projectName);

                // ========================================
                // DYNAMIC PROJECT SAFETY CHECK FROM EXCEL
                // ========================================

                Dictionary<string, string> projectData =
                    ExcelReader.ReadProjectInfo(excelPath);

                string expectedProject = "";

                if (projectData.ContainsKey("Target_EPLAN_Project"))
                {
                    expectedProject =
                        (projectData["Target_EPLAN_Project"] ?? "").Trim();
                }

                if (String.IsNullOrWhiteSpace(expectedProject))
                {
                    throw new Exception(
                        "Target_EPLAN_Project is missing in Excel Project_Info sheet."
                    );
                }

                if (!String.Equals(
                    projectName,
                    expectedProject,
                    StringComparison.OrdinalIgnoreCase))
                {
                    throw new Exception(
                        "Project safety check failed." +
                        "\nExpected project: " + expectedProject +
                        "\nActive project: " + projectName +
                        "\nNo pages were created."
                    );
                }

                report.AppendLine(
                    "Project safety check: PASSED"
                );

                // Get required DataModel types
                Type pagePropertyListType =
                    asm.GetType(
                        "Eplan.EplApi.DataModel.PagePropertyList");

                Type anyPropertyIdType =
                    asm.GetType(
                        "Eplan.EplApi.DataModel.AnyPropertyId");

                Type propertyValueType =
                    asm.GetType(
                        "Eplan.EplApi.DataModel.PropertyValue");

                Type pageType =
                    asm.GetType(
                        "Eplan.EplApi.DataModel.Page");

                Type documentType =
                    asm.GetType(
                        "Eplan.EplApi.DataModel.DocumentTypeManager+DocumentType");

                if (pagePropertyListType == null ||
                    anyPropertyIdType == null ||
                    propertyValueType == null ||
                    pageType == null ||
                    documentType == null)
                {
                    throw new Exception(
                        "One or more required EPLAN DataModel types were not found."
                    );
                }

                // Reflection methods
                MethodInfo setPropertyIdMethod =
                    anyPropertyIdType.GetMethod("SetPropertyId");

                MethodInfo setStringMethod =
                    propertyValueType.GetMethod(
                        "Set",
                        new Type[] { typeof(string) });

                Type multiLangType =
                    FindLoadedType(
                        "Eplan.EplApi.Base.MultiLangString");

                if (multiLangType == null)
                    throw new Exception("MultiLangString type not found.");

                MethodInfo setMultiLangMethod =
                    propertyValueType.GetMethod(
                        "Set",
                        new Type[] { multiLangType });

                MethodInfo setPropertyMethod =
                    pagePropertyListType.GetMethod(
                        "set_Property",
                        new Type[]
                        {
                            anyPropertyIdType,
                            propertyValueType
                        });

                MethodInfo createMethod =
                    pageType.GetMethod(
                        "Create",
                        new Type[]
                        {
                            project.GetType(),
                            documentType,
                            pagePropertyListType
                        });

                // Some EPLAN versions expose Create with a base Project
                // parameter. Find the compatible overload if necessary.
                if (createMethod == null)
                {
                    foreach (MethodInfo method in pageType.GetMethods())
                    {
                        if (method.Name != "Create")
                            continue;

                        ParameterInfo[] parameters =
                            method.GetParameters();

                        if (parameters.Length == 3 &&
                            parameters[1].ParameterType == documentType &&
                            parameters[2].ParameterType == pagePropertyListType &&
                            parameters[0].ParameterType.IsInstanceOfType(project))
                        {
                            createMethod = method;
                            break;
                        }
                    }
                }

                if (setPropertyIdMethod == null ||
                    setStringMethod == null ||
                    setMultiLangMethod == null ||
                    setPropertyMethod == null ||
                    createMethod == null)
                {
                    throw new Exception(
                        "Required EPLAN reflection method not found."
                    );
                }

                // Process Excel records

                // Process Excel records
                foreach (PageListRecord record in records)
                {
                    if (!String.Equals(
                        (record.CreatePage ?? "").Trim(),
                        "Yes",
                        StringComparison.OrdinalIgnoreCase))
                    {
                        continue;
                    }

                    try
                    {
                        string plant =
                            (record.StructureIdentifier ?? "")
                            .Trim().TrimStart('=');

                        string location =
                            (record.Location ?? "")
                            .Trim().TrimStart('+');

                        string pageNumber =
                            (record.PageNumber ?? "").Trim();

                        string identifyingName =
                            "=" + plant + "+" + location + "/" + pageNumber;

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
                                Enum.Parse(
                                    documentType,
                                    "Circuit",
                                    true);
                        }
                        else
                        {
                            throw new Exception(
                                "Unsupported Page_Type: " + pageTypeName);
                        }

                        // Duplicate check
                        if (PageExists(project, identifyingName))
                        {
                            skipped++;

                            report.AppendLine(
                                "SKIPPED | Excel row " + record.ExcelRow +
                                " | Page_ID: " + record.PageID +
                                " | " + identifyingName
                            );

                            continue;
                        }

                        // Create PagePropertyList
                        object propertyList =
                            Activator.CreateInstance(
                                pagePropertyListType);

                        // -------------------------------------
                        // SET PAGE NAME
                        // Property ID: 11000
                        // -------------------------------------

                        SetStringProperty(
                            propertyList,
                            11000,
                            pageNumber,
                            anyPropertyIdType,
                            propertyValueType,
                            setPropertyIdMethod,
                            setStringMethod,
                            setPropertyMethod
                        );

                        // -------------------------------------
                        // SET PAGE DESCRIPTION
                        // Property ID: 11011
                        // -------------------------------------

                        if (!String.IsNullOrWhiteSpace(record.PageDescription))
                        {
                            object multiLang =
                                CreateMultiLangString(
                                    record.PageDescription,
                                    multiLangType
                                );

                            object descriptionValue =
                                Activator.CreateInstance(propertyValueType);

                            setMultiLangMethod.Invoke(
                                descriptionValue,
                                new object[] { multiLang }
                            );

                            object descriptionPropertyId =
                                Activator.CreateInstance(anyPropertyIdType);

                            setPropertyIdMethod.Invoke(
                                descriptionPropertyId,
                                new object[] { 11011 }
                            );

                            setPropertyMethod.Invoke(
                                propertyList,
                                new object[]
                                {
                                    descriptionPropertyId,
                                    descriptionValue
                                }
                            );
                        }

                        // -------------------------------------
                        // CREATE PAGE
                        // -------------------------------------

                        object page =
                            Activator.CreateInstance(pageType);

                        createMethod.Invoke(
                            page,
                            new object[]
                            {
                                project,
                                eplanDocumentType,
                                propertyList
                            }
                        );

                        // ========================================
                        // UPDATE PAGE DESCRIPTION AFTER CREATION
                        // ========================================

                        if (!String.IsNullOrWhiteSpace(record.PageDescription))
                        {
                            object createdPagePropertyList =
                                Activator.CreateInstance(
                                    pagePropertyListType,
                                    new object[] { page }
                                );

                            object multiLang =
                                CreateMultiLangString(
                                    record.PageDescription,
                                    multiLangType
                                );

                            object descriptionValue =
                                Activator.CreateInstance(propertyValueType);

                            setMultiLangMethod.Invoke(
                                descriptionValue,
                                new object[] { multiLang }
                            );

                            object descriptionPropertyId =
                                Activator.CreateInstance(anyPropertyIdType);

                            setPropertyIdMethod.Invoke(
                                descriptionPropertyId,
                                new object[] { 11011 }
                            );

                            setPropertyMethod.Invoke(
                                createdPagePropertyList,
                                new object[]
                                {
                                    descriptionPropertyId,
                                    descriptionValue
                                }
                            );
                        }

                        // -------------------------------------
                        // SET PAGE NAME PARTS
                        // -------------------------------------

                        PropertyInfo namePartsProperty =
                            pageType.GetProperty("NameParts");

                        object nameParts =
                            namePartsProperty.GetValue(page, null);

                        SetStringProperty(
                            nameParts,
                            1100,
                            plant,
                            anyPropertyIdType,
                            propertyValueType,
                            setPropertyIdMethod,
                            setStringMethod,
                            setPropertyMethod
                        );

                        SetStringProperty(
                            nameParts,
                            1200,
                            location,
                            anyPropertyIdType,
                            propertyValueType,
                            setPropertyIdMethod,
                            setStringMethod,
                            setPropertyMethod
                        );

                        SetStringProperty(
                            nameParts,
                            11012,
                            pageNumber,
                            anyPropertyIdType,
                            propertyValueType,
                            setPropertyIdMethod,
                            setStringMethod,
                            setPropertyMethod
                        );

                        namePartsProperty.SetValue(
                            page,
                            nameParts,
                            null
                        );

                        // -------------------------------------
                        // VERIFY FINAL PAGE IDENTIFICATION
                        // Property ID: 11009
                        // -------------------------------------

                        MethodInfo getPropertyMethod =
                            pagePropertyListType.GetMethod(
                                "get_Property",
                                new Type[]
                                {
                                    anyPropertyIdType,
                                    typeof(int)
                                });

                        if (getPropertyMethod == null)
                        {
                            throw new Exception(
                                "Could not find PagePropertyList.get_Property(AnyPropertyId, Int32).");
                        }

                        object verifyPropertyList =
                            Activator.CreateInstance(
                                pagePropertyListType,
                                new object[] { page });

                        object verifyId =
                            Activator.CreateInstance(anyPropertyIdType);

                        setPropertyIdMethod.Invoke(
                            verifyId,
                            new object[] { 11009 });

                        // IMPORTANT: Getter requires two parameters.
                        object verifyValue =
                            getPropertyMethod.Invoke(
                                verifyPropertyList,
                                new object[] { verifyId, 0 });

                        if (verifyValue == null)
                        {
                            throw new Exception(
                                "PAGE_IDENTNAME property 11009 returned null.");
                        }

                        MethodInfo displayMethod =
                            verifyValue.GetType().GetMethod("GetDisplayString");

                        if (displayMethod == null)
                        {
                            throw new Exception(
                                "GetDisplayString method not found on PropertyValue.");
                        }

                        string actualName =
                            Convert.ToString(
                                displayMethod.Invoke(verifyValue, null));

                        // Clean EPLAN display format
                        actualName = actualName
                            .Replace("??_??@", "")
                            .Trim()
                            .TrimEnd(';');

                        // Verify identification
                        if (!string.Equals(
                            actualName,
                            identifyingName,
                            StringComparison.OrdinalIgnoreCase))
                        {
                            throw new Exception(
                                "Page identification verification failed. Expected: " +
                                identifyingName +
                                " | Actual: " + actualName);
                        }

                        created++;

                        report.AppendLine(
                            "CREATED | Excel row " + record.ExcelRow +
                            " | Page_ID: " + record.PageID +
                            " | " + actualName
                        );
                    }
                    catch (Exception ex)
                    {
                        failed++;

                        Exception actualException = ex;

                        while (actualException.InnerException != null)
                        {
                            actualException = actualException.InnerException;
                        }

                        report.AppendLine(
                            "FAILED | Excel row " + record.ExcelRow +
                            " | Page_ID: " + record.PageID +
                            " | Reason: " + actualException
                        );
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
                report.AppendLine("FATAL ERROR:");
                report.AppendLine(ex.ToString());
            }

            try
            {
                string directory =
                    Path.GetDirectoryName(ReportPath);

                if (!Directory.Exists(directory))
                    Directory.CreateDirectory(directory);

                File.WriteAllText(
                    ReportPath,
                    report.ToString()
                );
            }
            catch
            {
                report.AppendLine(
                    "WARNING: Could not save report file.");
            }

            return report.ToString();
        }


        // =========================================
        // SET STRING PROPERTY
        // =========================================

        private static void SetStringProperty(
            object propertyList,
            int propertyId,
            string value,
            Type anyPropertyIdType,
            Type propertyValueType,
            MethodInfo setPropertyIdMethod,
            MethodInfo setStringMethod,
            MethodInfo setPropertyMethod)
        {
            object id =
                Activator.CreateInstance(anyPropertyIdType);

            setPropertyIdMethod.Invoke(
                id,
                new object[] { propertyId }
            );

            object propertyValue =
                Activator.CreateInstance(propertyValueType);

            setStringMethod.Invoke(
                propertyValue,
                new object[] { value ?? "" }
            );

            setPropertyMethod.Invoke(
                propertyList,
                new object[]
                {
                    id,
                    propertyValue
                }
            );
        }


        // =========================================
        // CREATE MULTILANGSTRING
        // =========================================


        private static object CreateMultiLangString(
            string description,
            Type multiLangType)
        {
            object multiLang =
                Activator.CreateInstance(multiLangType);

            // Correct EPLAN language enum
            Type languageType =
                multiLangType.Assembly.GetType(
                    "Eplan.EplApi.Base.ISOCode+Language",
                    false
                );

            // Search all loaded assemblies if not found
            if (languageType == null)
            {
                foreach (Assembly loadedAsm in
                    AppDomain.CurrentDomain.GetAssemblies())
                {
                    languageType = loadedAsm.GetType(
                        "Eplan.EplApi.Base.ISOCode+Language",
                        false
                    );

                    if (languageType != null)
                        break;
                }
            }

            if (languageType == null)
                throw new Exception(
                    "EPLAN ISOCode.Language type not found."
                );

            // Confirm English US enum value
            object english =
                Enum.Parse(
                    languageType,
                    "L_en_US",
                    true
                );

            // Get AddString method
            MethodInfo addString =
                multiLangType.GetMethod(
                    "AddString",
                    new Type[]
                    {
                        languageType,
                        typeof(string)
                    }
                );

            if (addString == null)
                throw new Exception(
                    "MultiLangString.AddString method not found."
                );

            // Add English description
            addString.Invoke(
                multiLang,
                new object[]
                {
                    english,
                    description ?? ""
                }
            );

            return multiLang;
        }


        // =========================================
        // FIND LOADED TYPE
        // =========================================

        private static Type FindLoadedType(string fullName)
        {
            foreach (Assembly loadedAsm in
                AppDomain.CurrentDomain.GetAssemblies())
            {
                Type type =
                    loadedAsm.GetType(fullName, false);

                if (type != null)
                    return type;
            }

            return null;
        }


        // =========================================
        // CHECK IF PAGE ALREADY EXISTS
        // =========================================

        private static bool PageExists(
            object project,
            string identifyingName)
        {
            PropertyInfo pagesProperty =
                project.GetType().GetProperty("Pages");

            if (pagesProperty == null)
                throw new Exception(
                    "Project.Pages property not found.");

            object pages =
                pagesProperty.GetValue(project, null);

            if (pages == null)
                return false;

            foreach (object existingPage in
                (System.Collections.IEnumerable)pages)
            {
                PropertyInfo nameProperty =
                    existingPage.GetType().GetProperty(
                        "IdentifyingName");

                if (nameProperty == null)
                    continue;

                string existingName =
                    Convert.ToString(
                        nameProperty.GetValue(
                            existingPage,
                            null
                        )
                    );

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
    }
}

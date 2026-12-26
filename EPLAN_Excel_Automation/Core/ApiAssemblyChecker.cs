
namespace EplanExcelAutomation
{
    public static class ApiAssemblyChecker
    {
        public static string InspectPageAPI()
        {
            try
            {
                string dllPath =
                    @"E:\Eplan\Platform\2026.0.3\Bin\Eplan.EplApi.DataModelu.dll";

                Assembly assembly = Assembly.LoadFrom(dllPath);

                StringBuilder report = new StringBuilder();

                // Inspect Page class
                Type pageType = assembly.GetType(
                    "Eplan.EplApi.DataModel.Page", true);

                report.AppendLine("===== PAGE CLASS =====");
                report.AppendLine(pageType.FullName);

                report.AppendLine("\n--- Constructors ---");

                foreach (ConstructorInfo c in pageType.GetConstructors())
                {
                    report.AppendLine(c.ToString());
                }

                report.AppendLine("\n--- Create methods ---");

                foreach (MethodInfo m in pageType.GetMethods(
                    BindingFlags.Public |
                    BindingFlags.Instance |
                    BindingFlags.Static))
                {
                    if (m.Name == "Create")
                    {
                        report.AppendLine(m.ToString());
                    }
                }

                // Inspect ProjectManager
                Type managerType = assembly.GetType(
                    "Eplan.EplApi.DataModel.ProjectManager", false);

                report.AppendLine("\n===== PROJECT MANAGER =====");

                if (managerType != null)
                {
                    report.AppendLine(managerType.FullName);

                    foreach (ConstructorInfo c in managerType.GetConstructors())
                        report.AppendLine("Constructor: " + c.ToString());

                    foreach (PropertyInfo p in managerType.GetProperties())
                        report.AppendLine("Property: " + p.ToString());
                }
                else
                {
                    report.AppendLine("ProjectManager type not found.");
                }

                // Inspect other relevant types
                string[] typeNames = new string[]
                {
                    "Eplan.EplApi.DataModel.Project",
                    "Eplan.EplApi.DataModel.DocumentTypeManager",
                    "Eplan.EplApi.DataModel.LockingStep"
                };

                foreach (string typeName in typeNames)
                {
                    Type t = assembly.GetType(typeName, false);

                    report.AppendLine("\n===== " + typeName + " =====");

                    if (t == null)
                    {
                        report.AppendLine("Type not found.");
                        continue;
                    }

                    report.AppendLine("Type found.");

                    foreach (ConstructorInfo c in t.GetConstructors())
                        report.AppendLine("Constructor: " + c.ToString());

                    foreach (PropertyInfo p in t.GetProperties())
                        report.AppendLine("Property: " + p.ToString());

                    foreach (MethodInfo m in t.GetMethods(
                        BindingFlags.Public |
                        BindingFlags.Instance |
                        BindingFlags.Static |
                        BindingFlags.DeclaredOnly))
                    {
                        if (m.Name == "Create" ||
                            m.Name == "Lock" ||
                            m.Name == "Dispose")
                        {
                            report.AppendLine("Method: " + m.ToString());
                        }
                    }
                }

                return report.ToString();
            }
            catch (Exception ex)
            {
                return "API INSPECTION FAILED:\n" + ex.ToString();
            }
        }



        public static string InspectProjectManager()
        {
            try
            {
                Assembly asm = Assembly.LoadFrom(
                    @"E:\Eplan\Platform\2026.0.3\Bin\Eplan.EplApi.DataModelu.dll"
                );

                Type managerType = asm.GetType(
                    "Eplan.EplApi.DataModel.ProjectManager"
                );

                object manager = Activator.CreateInstance(managerType);

                StringBuilder sb = new StringBuilder();

                sb.AppendLine("PROJECT MANAGER TEST");

                PropertyInfo lockProperty =
                    managerType.GetProperty("LockProjectByDefault");

                sb.AppendLine(
                    "LockProjectByDefault available: " +
                    (lockProperty != null)
                );

                if (lockProperty != null && lockProperty.CanWrite)
                {
                    lockProperty.SetValue(manager, false, null);
                    sb.AppendLine("LockProjectByDefault set to false.");
                }

                PropertyInfo projectsProperty =
                    managerType.GetProperty("OpenProjects");

                sb.AppendLine(
                    "OpenProjects property available: " +
                    (projectsProperty != null)
                );

                try
                {
                    Array projects = (Array)projectsProperty.GetValue(
                        manager, null
                    );

                    sb.AppendLine("Open projects: " + projects.Length);
                }
                catch (Exception ex)
                {
                    sb.AppendLine("OpenProjects error: " + ex);
                }

                try
                {
                    object currentProject =
                        managerType.GetProperty("CurrentProject")
                        .GetValue(manager, null);

                    sb.AppendLine(
                        "CurrentProject: " +
                        (currentProject == null ? "NULL" : "AVAILABLE")
                    );
                }
                catch (Exception ex)
                {
                    sb.AppendLine("CurrentProject error: " + ex);
                }

                string path = @"E:\Temp\EPLAN_ProjectManager_Test.txt";

                File.WriteAllText(path, sb.ToString());

                return "Test completed: " + path;
            }
            catch (Exception ex)
            {
                return ex.ToString();
            }
        }


        public static string InspectCurrentProject()
        {
            try
            {
                Assembly asm = Assembly.LoadFrom(
                    @"E:\Eplan\Platform\2026.0.3\Bin\Eplan.EplApi.DataModelu.dll"
                );

                Type managerType = asm.GetType(
                    "Eplan.EplApi.DataModel.ProjectManager"
                );

                object manager = Activator.CreateInstance(managerType);

                managerType.GetProperty("LockProjectByDefault")
                    .SetValue(manager, false, null);

                object project = managerType.GetProperty("CurrentProject")
                    .GetValue(manager, null);

                if (project == null)
                    return "No current project found.";

                Type projectType = project.GetType();

                StringBuilder sb = new StringBuilder();

                sb.AppendLine("CURRENT PROJECT");
                sb.AppendLine("------------------------");

                string[] properties =
                {
                    "ProjectName",
                    "ProjectFullName",
                    "ProjectDirectoryPath",
                    "IsOpen",
                    "IsLocked",
                    "IsReadOnly"
                };

                foreach (string name in properties)
                {
                    PropertyInfo p = projectType.GetProperty(name);

                    if (p != null)
                    {
                        object value = p.GetValue(project, null);
                        sb.AppendLine(name + ": " + value);
                    }
                }

                Array pages = (Array)projectType.GetProperty("Pages")
                    .GetValue(project, null);

                sb.AppendLine();
                sb.AppendLine("EXISTING PAGES");
                sb.AppendLine("------------------------");
                sb.AppendLine("Page count: " + pages.Length);

                foreach (object page in pages)
                {
                    Type pageType = page.GetType();

                    sb.AppendLine();
                    sb.AppendLine("PAGE");

                    string[] pageProperties =
                    {
                        "Name",
                        "PageName",
                        "FullName",
                        "PageType"
                    };

                    foreach (string name in pageProperties)
                    {
                        PropertyInfo p = pageType.GetProperty(name);

                        if (p != null)
                        {
                            try
                            {
                                sb.AppendLine(
                                    name + ": " + p.GetValue(page, null)
                                );
                            }
                            catch
                            {
                                sb.AppendLine(name + ": <read failed>");
                            }
                        }
                    }
                }

                string path = @"E:\Temp\EPLAN_CurrentProject.txt";

                File.WriteAllText(path, sb.ToString());

                return "Inspection completed: " + path;
            }
            catch (Exception ex)
            {
                return ex.ToString();
            }
        }

        public static string InspectExistingPageProperties()
        {
            try
            {
                Assembly asm = Assembly.LoadFrom(
                    @"E:\Eplan\Platform\2026.0.3\Bin\Eplan.EplApi.DataModelu.dll"
                );

                Type managerType = asm.GetType(
                    "Eplan.EplApi.DataModel.ProjectManager"
                );

                object manager = Activator.CreateInstance(managerType);

                managerType.GetProperty("LockProjectByDefault")
                    .SetValue(manager, false, null);

                object project = managerType.GetProperty("CurrentProject")
                    .GetValue(manager, null);

                Array pages = (Array)project.GetType()
                    .GetProperty("Pages")
                    .GetValue(project, null);

                object selectedPage = null;

                foreach (object page in pages)
                {
                    PropertyInfo nameProperty = null;

                    foreach (PropertyInfo p in page.GetType().GetProperties(
                        BindingFlags.Public |
                        BindingFlags.Instance))
                    {
                        if (p.Name == "Name" &&
                            p.GetIndexParameters().Length == 0)
                        {
                            nameProperty = p;
                            break;
                        }
                    }

                    if (nameProperty == null)
                        continue;

                    string name = Convert.ToString(
                        nameProperty.GetValue(page, null)
                    );

                    if (name == "=000+S1/320")
                    {
                        selectedPage = page;
                        break;
                    }
                }

                if (selectedPage == null)
                    return "Test page not found.";

                StringBuilder sb = new StringBuilder();

                sb.AppendLine("SELECTED PAGE: =000+S1/320");

                Type pageType = selectedPage.GetType();

                sb.AppendLine("\nPAGE CLASS: " + pageType.FullName);

                foreach (PropertyInfo p in pageType.GetProperties(
                    BindingFlags.Public |
                    BindingFlags.Instance))
                {
                    sb.AppendLine("PAGE PROPERTY: " + p.Name);
                }

                PropertyInfo propertiesProperty = null;

                foreach (PropertyInfo p in pageType.GetProperties(
                    BindingFlags.Public |
                    BindingFlags.Instance))
                {
                    if (p.Name == "Properties" &&
                        p.GetIndexParameters().Length == 0)
                    {
                        propertiesProperty = p;

                        if (p.PropertyType.FullName ==
                            "Eplan.EplApi.DataModel.PagePropertyList")
                        {
                            break;
                        }
                    }
                }

                if (propertiesProperty == null)
                    return "Page Properties property not found.";

                if (propertiesProperty == null)
                    return "Page Properties property not found.";

                object propertyList =
                    propertiesProperty.GetValue(selectedPage, null);

                Type listType = propertyList.GetType();

                sb.AppendLine("\nPROPERTY LIST: " + listType.FullName);

                foreach (PropertyInfo p in listType.GetProperties(
                    BindingFlags.Public |
                    BindingFlags.Instance))
                {
                    if (p.GetIndexParameters().Length > 0)
                        continue;

                    try
                    {
                        object value = p.GetValue(propertyList, null);

                        if (value == null)
                            continue;

                        string display = value.ToString();

                        MethodInfo displayMethod =
                            value.GetType().GetMethod("GetDisplayString");

                        if (displayMethod != null)
                        {
                            object result = displayMethod.Invoke(
                                value, null
                            );

                            if (result != null)
                                display = result.ToString();
                        }

                        sb.AppendLine(
                            p.Name + " = " + display
                        );
                    }
                    catch
                    {
                        // Ignore properties that cannot be read.
                    }
                }

                string path = @"E:\Temp\EPLAN_ExistingPageProperties.txt";

                File.WriteAllText(path, sb.ToString());

                return "Inspection completed: " + path;
            }
            catch (Exception ex)
            {
                return ex.ToString();
            }
        }


        private static string SafeFormat(object value)
        {
            if (value == null)
                return "";

            Type type = value.GetType();

            // Avoid calling ToString() on EPLAN PropertyValue objects
            if (type.FullName != null &&
                type.FullName.Contains("PropertyValue"))
            {
                return "[PropertyValue - skipped]";
            }

            if (type.IsPrimitive ||
                type.IsEnum ||
                value is string ||
                value is decimal)
            {
                return Convert.ToString(
                    value,
                    System.Globalization.CultureInfo.InvariantCulture
                );
            }

            return "[Object: " + type.FullName + "]";
        }



        public static string InspectPagePropertyIds()
        {
            try
            {
                string dllPath =
                    @"E:\Eplan\Platform\2026.0.3\Bin\Eplan.EplApi.DataModelu.dll";

                string outputPath =
                    @"E:\Temp\EPLAN_PageProperty_Mapping.txt";

                System.Text.StringBuilder report =
                    new System.Text.StringBuilder();

                report.AppendLine("EPLAN PAGE PROPERTY ID REPORT");
                report.AppendLine("============================");
                report.AppendLine();

                // 1. Load DataModel assembly
                Assembly asm = Assembly.LoadFrom(dllPath);

                report.AppendLine("Assembly loaded: " + asm.FullName);

                // 2. Initialize ProjectManager
                Type managerType =
                    asm.GetType("Eplan.EplApi.DataModel.ProjectManager");

                object manager = Activator.CreateInstance(managerType);

                PropertyInfo lockProperty =
                    managerType.GetProperty("LockProjectByDefault");

                if (lockProperty != null)
                    lockProperty.SetValue(manager, false, null);

                // 3. Get current project
                object project =
                    managerType.GetProperty("CurrentProject")
                            .GetValue(manager, null);

                if (project == null)
                    throw new Exception("No current EPLAN project found.");

                report.AppendLine("Project: " +
                    project.GetType().GetProperty("ProjectName")
                        .GetValue(project, null));

                // 4. Find target page
                object pages =
                    project.GetType().GetProperty("Pages")
                        .GetValue(project, null);

                object targetPage = null;

                foreach (object page in (System.Collections.IEnumerable)pages)
                {
                    PropertyInfo identifyingName =
                        page.GetType().GetProperty("IdentifyingName");

                    if (identifyingName == null)
                        continue;

                    object pageName =
                        identifyingName.GetValue(page, null);

                    if (pageName != null &&
                        Convert.ToString(pageName) == "=000+S1/320")
                    {
                        targetPage = page;
                        break;
                    }
                }

                if (targetPage == null)
                    throw new Exception("Page =000+S1/320 not found.");

                report.AppendLine("Target page found: =000+S1/320");
                report.AppendLine();

                // 5. Get non-indexed PagePropertyList
                object pagePropertyList = null;

                foreach (PropertyInfo property in
                    targetPage.GetType().GetProperties(
                        BindingFlags.Public | BindingFlags.Instance))
                {
                    if (property.Name != "Properties")
                        continue;

                    if (property.GetIndexParameters().Length > 0)
                        continue;

                    if (property.PropertyType.FullName != null &&
                        property.PropertyType.FullName.Contains("PagePropertyList"))
                    {
                        pagePropertyList =
                            property.GetValue(targetPage, null);

                        break;
                    }
                }

                if (pagePropertyList == null)
                    throw new Exception("PagePropertyList not found.");

                Type listType = pagePropertyList.GetType();

                // 6. Read ExistingIds and ExistingValues
                PropertyInfo idsProperty =
                    listType.GetProperty("ExistingIds");

                PropertyInfo valuesProperty =
                    listType.GetProperty("ExistingValues");

                if (idsProperty == null || valuesProperty == null)
                    throw new Exception(
                        "ExistingIds or ExistingValues property not found.");

                Array existingIds =
                    idsProperty.GetValue(pagePropertyList, null) as Array;

                Array existingValues =
                    valuesProperty.GetValue(pagePropertyList, null) as Array;

                if (existingIds == null)
                    throw new Exception("ExistingIds array is null.");

                report.AppendLine("Existing IDs: " + existingIds.Length);

                report.AppendLine(
                    "Existing Values: " +
                    (existingValues == null ? 0 : existingValues.Length));

                report.AppendLine();
                report.AppendLine("PROPERTY MAPPING");
                report.AppendLine("----------------");

                // 7. Inspect each property ID
                for (int i = 0; i < existingIds.Length; i++)
                {
                    object id = existingIds.GetValue(i);

                    if (id == null)
                        continue;

                    Type idType = id.GetType();

                    string idString = "";
                    string idInt = "";
                    string indexString = "";

                    PropertyInfo asStringProperty =
                        idType.GetProperty("AsString");

                    PropertyInfo asIntProperty =
                        idType.GetProperty("AsInt");

                    PropertyInfo indexProperty =
                        idType.GetProperty("Index");

                    if (asStringProperty != null)
                    {
                        object value =
                            asStringProperty.GetValue(id, null);

                        if (value is string)
                            idString = (string)value;
                    }

                    if (asIntProperty != null)
                    {
                        object value =
                            asIntProperty.GetValue(id, null);

                        if (value != null &&
                            (value is int || value is short ||
                            value is ushort || value is long))
                        {
                            idInt = Convert.ToString(value);
                        }
                    }

                    if (indexProperty != null)
                    {
                        object value =
                            indexProperty.GetValue(id, null);

                        if (value != null &&
                            (value is int || value is short ||
                            value is ushort))
                        {
                            indexString = Convert.ToString(value);
                        }
                    }

                    report.AppendLine();
                    report.AppendLine("Array Index: " + i);
                    report.AppendLine("Property ID: " + idString);
                    report.AppendLine("Numeric ID: " + idInt);
                    report.AppendLine("Property Index: " + indexString);

                    // 8. Inspect PropertyDefinition safely
                    try
                    {
                        PropertyInfo definitionProperty =
                            idType.GetProperty("Definition");

                        if (definitionProperty != null)
                        {
                            object definition =
                                definitionProperty.GetValue(id, null);

                            if (definition != null)
                            {
                                Type definitionType = definition.GetType();

                                report.AppendLine(
                                    "Definition Type: " +
                                    definitionType.FullName);

                                foreach (PropertyInfo defProp in
                                    definitionType.GetProperties(
                                        BindingFlags.Public |
                                        BindingFlags.Instance))
                                {
                                    try
                                    {
                                        if (defProp.GetIndexParameters().Length > 0)
                                            continue;

                                        Type valueType = defProp.PropertyType;

                                        // Only read simple values.
                                        if (valueType != typeof(string) &&
                                            !valueType.IsPrimitive &&
                                            !valueType.IsEnum &&
                                            valueType != typeof(decimal))
                                            continue;

                                        object defValue =
                                            defProp.GetValue(definition, null);

                                        if (defValue == null)
                                            continue;

                                        string formatted =
                                            Convert.ToString(defValue);

                                        if (!string.IsNullOrEmpty(formatted))
                                        {
                                            report.AppendLine(
                                                "  " + defProp.Name +
                                                " = " + formatted);
                                        }
                                    }
                                    catch
                                    {
                                        // Ignore inaccessible properties.
                                    }
                                }
                            }
                        }
                    }
                    catch
                    {
                        report.AppendLine("Definition inspection skipped.");
                    }
                }

                // 9. Save report
                Directory.CreateDirectory(
                    Path.GetDirectoryName(outputPath));

                File.WriteAllText(outputPath, report.ToString());

                return
                    "PAGE PROPERTY INSPECTION SUCCESSFUL\n" +
                    "Properties: " + existingIds.Length + "\n" +
                    "Report: " + outputPath;
            }
            catch (Exception ex)
            {
                return "ERROR:\n" + ex.ToString();
            }
        }



        // public static string InspectPageCreationTypes()
        // {
        //     try
        //     {
        //         string dllPath =
        //             @"E:\Eplan\Platform\2026.0.3\Bin\Eplan.EplApi.DataModelu.dll";

        //         StringBuilder report = new StringBuilder();

        //         Assembly asm = Assembly.LoadFrom(dllPath);

        //         report.AppendLine("PAGE CREATION TYPE INSPECTION");
        //         report.AppendLine("============================");

        //         // Inspect DocumentType
        //         Type documentType =
        //             asm.GetType("Eplan.EplApi.DataModel.DocumentType");

        //         if (documentType == null)
        //         {
        //             report.AppendLine("DocumentType type not found.");
        //         }
        //         else
        //         {
        //             report.AppendLine();
        //             report.AppendLine("DOCUMENT TYPE");

        //             report.AppendLine("Full name: " + documentType.FullName);
        //             report.AppendLine("Is Enum: " + documentType.IsEnum);

        //             if (documentType.IsEnum)
        //             {
        //                 foreach (string name in
        //                     Enum.GetNames(documentType))
        //                 {
        //                     object value =
        //                         Enum.Parse(documentType, name);

        //                     report.AppendLine(
        //                         name + " = " +
        //                         Convert.ToInt32(value));
        //                 }
        //             }
        //         }

        //         // Inspect PagePropertyList
        //         Type listType =
        //             asm.GetType(
        //                 "Eplan.EplApi.DataModel.PagePropertyList");

        //         report.AppendLine();
        //         report.AppendLine("PAGE PROPERTY LIST");
        //         report.AppendLine("------------------");

        //         if (listType == null)
        //         {
        //             report.AppendLine("PagePropertyList not found.");
        //         }
        //         else
        //         {
        //             report.AppendLine("Constructors:");

        //             foreach (ConstructorInfo constructor in
        //                 listType.GetConstructors())
        //             {
        //                 report.AppendLine(constructor.ToString());
        //             }

        //             report.AppendLine();
        //             report.AppendLine("Property setter methods:");

        //             foreach (MethodInfo method in
        //                 listType.GetMethods(
        //                     BindingFlags.Public |
        //                     BindingFlags.Instance))
        //             {
        //                 if (method.Name == "set_Property")
        //                 {
        //                     report.AppendLine(method.ToString());
        //                 }
        //             }
        //         }

        //         string outputPath =
        //             @"E:\Temp\EPLAN_PageCreationTypes.txt";

        //         File.WriteAllText(outputPath, report.ToString());

        //         return "INSPECTION SUCCESSFUL\n" + outputPath;
        //     }
        //     catch (Exception ex)
        //     {
        //         return "ERROR:\n" + ex.ToString();
        //     }
        // }



        // public static string InspectPageCreationTypes()
        // {
        //     try
        //     {
        //         string dllPath =
        //             @"E:\Eplan\Platform\2026.0.3\Bin\Eplan.EplApi.DataModelu.dll";

        //         Assembly asm = Assembly.LoadFrom(dllPath);

        //         StringBuilder report = new StringBuilder();

        //         report.AppendLine("PAGE.CREATE PARAMETER INSPECTION");
        //         report.AppendLine("================================");

        //         Type pageType =
        //             asm.GetType("Eplan.EplApi.DataModel.Page");

        //         if (pageType == null)
        //             throw new Exception("Page type not found.");

        //         // Inspect Page.Create methods
        //         report.AppendLine();
        //         report.AppendLine("PAGE.CREATE METHODS");
        //         report.AppendLine("-------------------");

        //         foreach (MethodInfo method in pageType.GetMethods(
        //             BindingFlags.Public |
        //             BindingFlags.Instance |
        //             BindingFlags.Static))
        //         {
        //             if (method.Name != "Create")
        //                 continue;

        //             report.AppendLine();
        //             report.AppendLine(method.ToString());

        //             ParameterInfo[] parameters =
        //                 method.GetParameters();

        //             foreach (ParameterInfo parameter in parameters)
        //             {
        //                 Type parameterType = parameter.ParameterType;

        //                 report.AppendLine(
        //                     "Parameter: " + parameter.Name);

        //                 report.AppendLine(
        //                     "Type: " + parameterType.FullName);

        //                 report.AppendLine(
        //                     "Assembly: " +
        //                     parameterType.Assembly.FullName);

        //                 report.AppendLine(
        //                     "Is Enum: " + parameterType.IsEnum);

        //                 if (parameterType.IsEnum)
        //                 {
        //                     report.AppendLine("Enum Values:");

        //                     foreach (string name in
        //                         Enum.GetNames(parameterType))
        //                     {
        //                         object value =
        //                             Enum.Parse(parameterType, name);

        //                         report.AppendLine(
        //                             name + " = " +
        //                             Convert.ToInt32(value));
        //                     }
        //                 }
        //             }
        //         }

        //         // Inspect PropertyValue constructors and Set methods
        //         Type valueType =
        //             asm.GetType(
        //                 "Eplan.EplApi.DataModel.PropertyValue");

        //         report.AppendLine();
        //         report.AppendLine("PROPERTY VALUE");
        //         report.AppendLine("--------------");

        //         if (valueType != null)
        //         {
        //             report.AppendLine("Constructors:");

        //             foreach (ConstructorInfo constructor in
        //                 valueType.GetConstructors())
        //             {
        //                 report.AppendLine(constructor.ToString());
        //             }

        //             report.AppendLine();
        //             report.AppendLine("Set methods:");

        //             foreach (MethodInfo method in
        //                 valueType.GetMethods(
        //                     BindingFlags.Public |
        //                     BindingFlags.Instance))
        //             {
        //                 if (method.Name == "Set")
        //                     report.AppendLine(method.ToString());
        //             }
        //         }

        //         string outputPath =
        //             @"E:\Temp\EPLAN_PageCreateParameters.txt";

        //         File.WriteAllText(outputPath, report.ToString());

        //         return "INSPECTION SUCCESSFUL\n" + outputPath;
        //     }
        //     catch (Exception ex)
        //     {
        //         return "ERROR:\n" + ex.ToString();
        //     }
        // }



        public static string TestPagePropertyList()
        {
            string path = @"E:\Temp\EPLAN_PagePropertyList_Test.txt";
            StringBuilder log = new StringBuilder();

            Action<string> WriteLog = delegate(string message)
            {
                log.AppendLine(message);
                File.WriteAllText(path, log.ToString());
            };

            try
            {
                Assembly asm = Assembly.LoadFrom(
                    @"E:\Eplan\Platform\2026.0.3\Bin\Eplan.EplApi.DataModelu.dll"
                );

                WriteLog("1. Assembly loaded");

                Type managerType = asm.GetType(
                    "Eplan.EplApi.DataModel.ProjectManager");

                object manager = Activator.CreateInstance(managerType);

                managerType.GetProperty("LockProjectByDefault")
                    .SetValue(manager, false, null);

                object project = managerType.GetProperty("CurrentProject")
                    .GetValue(manager, null);

                WriteLog("2. Active project retrieved");

                Type pageType = asm.GetType(
                    "Eplan.EplApi.DataModel.Page");

                System.Collections.IEnumerable pages =
                    (System.Collections.IEnumerable)
                    project.GetType().GetProperty("Pages").GetValue(project, null);

                object targetPage = null;

                foreach (object page in pages)
                {
                    string identifyingName = Convert.ToString(
                        pageType.GetProperty("Name")
                            .GetValue(page, null));

                    string displayedName = Convert.ToString(
                        pageType.GetProperty("Name")
                            .GetValue(page, null));

                    WriteLog("Page Name: [" + identifyingName + "]");

                    WriteLog("Found page: [" + identifyingName + "]");

                    if (identifyingName.Contains("+S1/001"))
                    {
                        targetPage = page;
                        WriteLog("EXACT TARGET FOUND: " + identifyingName);
                        break;
                    }
                }

                if (targetPage == null)
                    throw new Exception("Page containing number 001 not found.");

                WriteLog("3. Target page found");

                Type listType = asm.GetType(
                    "Eplan.EplApi.DataModel.PagePropertyList");

                object propertyList = Activator.CreateInstance(
                    listType, new object[] { targetPage });

                WriteLog("4. PagePropertyList created for actual page");

                Type idType = asm.GetType(
                    "Eplan.EplApi.DataModel.AnyPropertyId");

                Type valueType = asm.GetType(
                    "Eplan.EplApi.DataModel.PropertyValue");

                MethodInfo setId = idType.GetMethod("SetPropertyId");

                MethodInfo getter = listType.GetMethod(
                    "get_Property",
                    new Type[] { idType, typeof(int) });

                MethodInfo getDisplay = valueType.GetMethod(
                    "GetDisplayString",
                    Type.EmptyTypes);

                int[] ids = { 1100, 1200, 11012, 11009, 19022, 19023 };

                foreach (int id in ids)
                {
                    try
                    {
                        object propertyId = Activator.CreateInstance(idType);
                        setId.Invoke(propertyId, new object[] { id });

                        object value = getter.Invoke(
                            propertyList,
                            new object[] { propertyId, 0 });

                        string display = value == null
                            ? "<null>"
                            : Convert.ToString(
                                getDisplay.Invoke(value, null));

                        WriteLog("Property ID " + id + " = " + display);
                    }
                    catch (Exception ex)
                    {
                        WriteLog("Property ID " + id +
                            " ERROR: " + ex.GetBaseException().Message);
                    }
                }

                WriteLog("5. TEST COMPLETED");
            }
            catch (Exception ex)
            {
                WriteLog("ERROR: " + ex.GetBaseException().ToString());
            }

            return "Diagnostic completed. Check E:\\Temp\\EPLAN_PagePropertyList_Test.txt";
        }


        // public static string TestPageCreation()
        // {
        //     string logPath = @"E:\Temp\EPLAN_PageCreation_Test.txt";
        //     StringBuilder log = new StringBuilder();

        //     Action<string> WriteLog = delegate(string message)
        //     {
        //         log.AppendLine(message);
        //         File.WriteAllText(logPath, log.ToString());
        //     };

        //     try
        //     {
        //         // STEP 1: Load assembly
        //         Assembly asm = Assembly.LoadFrom(
        //             @"E:\Eplan\Platform\2026.0.3\Bin\Eplan.EplApi.DataModelu.dll"
        //         );

        //         WriteLog("1. Assembly loaded SUCCESS");

        //         // STEP 2: Initialize ProjectManager
        //         Type managerType = asm.GetType(
        //             "Eplan.EplApi.DataModel.ProjectManager"
        //         );

        //         object manager = Activator.CreateInstance(managerType);

        //         managerType.GetProperty("LockProjectByDefault")
        //             .SetValue(manager, false, null);

        //         WriteLog("2. ProjectManager initialized SUCCESS");

        //         // STEP 3: Get current project
        //         object project = managerType.GetProperty("CurrentProject")
        //             .GetValue(manager, null);

        //         if (project == null)
        //             throw new Exception("No active EPLAN project found.");

        //         WriteLog("3. Current project retrieved SUCCESS");

        //         // STEP 4: Get project name
        //         Type projectType = project.GetType();

        //         string projectName = Convert.ToString(
        //             projectType.GetProperty("ProjectName")
        //                 .GetValue(project, null)
        //         );

        //         WriteLog("4. Active project: " + projectName);

        //         // STEP 5: Create PagePropertyList
        //         Type listType = asm.GetType(
        //             "Eplan.EplApi.DataModel.PagePropertyList"
        //         );

        //         object propertyList = Activator.CreateInstance(listType);

        //         WriteLog("5. PagePropertyList created SUCCESS");

        //         // STEP 6: Create AnyPropertyId
        //         Type idType = asm.GetType(
        //             "Eplan.EplApi.DataModel.AnyPropertyId"
        //         );

        //         object propertyId = Activator.CreateInstance(idType);

        //         idType.GetMethod("SetPropertyId")
        //             .Invoke(propertyId, new object[] { 11000 });

        //         WriteLog("6. Page name PropertyId assigned SUCCESS");

        //         // STEP 7: Create PropertyValue
        //         Type valueType = asm.GetType(
        //             "Eplan.EplApi.DataModel.PropertyValue"
        //         );

        //         object propertyValue = Activator.CreateInstance(valueType);

        //         valueType.GetMethod(
        //             "Set",
        //             new Type[] { typeof(string) }
        //         ).Invoke(
        //             propertyValue,
        //             new object[] { "=000+S1/100" }
        //         );

        //         WriteLog("7. Page name value assigned SUCCESS");

        //         // STEP 8: Assign property to PagePropertyList
        //         MethodInfo setter = listType.GetMethod(
        //             "set_Property",
        //             new Type[] { idType, valueType }
        //         );

        //         setter.Invoke(
        //             propertyList,
        //             new object[] { propertyId, propertyValue }
        //         );

        //         WriteLog("8. PagePropertyList populated SUCCESS");

        //         // STEP 9: Get DocumentType enum
        //         Type documentType = asm.GetType(
        //             "Eplan.EplApi.DataModel.DocumentTypeManager+DocumentType"
        //         );

        //         object circuitType = Enum.Parse(
        //             documentType,
        //             "Circuit"
        //         );

        //         WriteLog("9. DocumentType.Circuit selected SUCCESS");

        //         // STEP 10: Create Page object
        //         Type pageType = asm.GetType(
        //             "Eplan.EplApi.DataModel.Page"
        //         );

        //         object page = Activator.CreateInstance(pageType);

        //         WriteLog("10. Page object created SUCCESS");

        //         // STEP 11: Find Page.Create(Project, DocumentType, PagePropertyList)
        //         MethodInfo createMethod = pageType.GetMethod(
        //             "Create",
        //             new Type[] {
        //                 projectType,
        //                 documentType,
        //                 listType
        //             }
        //         );

        //         if (createMethod == null)
        //             throw new Exception("Required Page.Create method not found.");

        //         WriteLog("11. Page.Create method found SUCCESS");

        //         // STEP 12: Create page
        //         createMethod.Invoke(
        //             page,
        //             new object[] {
        //                 project,
        //                 circuitType,
        //                 propertyList
        //             }
        //         );

        //         WriteLog("12. Page.Create invoked SUCCESS");

        //         // STEP 13: Read created page name
        //         object createdName = pageType.GetProperty("Name")
        //             .GetValue(page, null);

        //         WriteLog("13. Created page name: " +
        //             Convert.ToString(createdName));

        //         WriteLog("--------------------------------");
        //         WriteLog("PAGE CREATION TEST PASSED");

        //     }
        //     catch (Exception ex)
        //     {
        //         WriteLog("PAGE CREATION TEST FAILED");
        //         WriteLog(ex.ToString());

        //         if (ex.InnerException != null)
        //         {
        //             WriteLog("INNER EXCEPTION:");
        //             WriteLog(ex.InnerException.ToString());
        //         }
        //     }

        //     return "Test completed. Check E:\\Temp\\EPLAN_PageCreation_Test.txt";
        // }

        public static string InspectStructurePropertyAccess()
        {
            string path = @"E:\Temp\EPLAN_StructurePropertyAccess.txt";
            StringBuilder log = new StringBuilder();

            try
            {
                Assembly asm = Assembly.LoadFrom(
                    @"E:\Eplan\Platform\2026.0.3\Bin\Eplan.EplApi.DataModelu.dll"
                );

                Type idType = asm.GetType(
                    "Eplan.EplApi.DataModel.AnyPropertyId"
                );

                int[] ids = { 1100, 1200, 19022, 19023 };

                foreach (int id in ids)
                {
                    log.AppendLine("--------------------------------");
                    log.AppendLine("PROPERTY ID: " + id);

                    try
                    {
                        object propertyId = Activator.CreateInstance(idType);

                        idType.GetMethod("SetPropertyId").Invoke(
                            propertyId,
                            new object[] { id }
                        );

                        object definition = idType.GetProperty("Definition")
                            .GetValue(propertyId, null);

                        if (definition == null)
                        {
                            log.AppendLine("Definition: NULL");
                            continue;
                        }

                        Type definitionType = definition.GetType();

                        string[] propertyNames =
                        {
                            "Name",
                            "IsReadOnly",
                            "IsIndexed",
                            "Type",
                            "PropertyType",
                            "DataType",
                            "MaxIndex"
                        };

                        foreach (string name in propertyNames)
                        {
                            PropertyInfo property =
                                definitionType.GetProperty(name);

                            if (property == null)
                                continue;

                            try
                            {
                                object value = property.GetValue(
                                    definition, null);

                                log.AppendLine(
                                    name + " = " +
                                    (value == null ? "NULL" : value.ToString())
                                );
                            }
                            catch (Exception ex)
                            {
                                log.AppendLine(
                                    name + " = ERROR: " + ex.Message
                                );
                            }
                        }
                    }
                    catch (Exception ex)
                    {
                        log.AppendLine("PROPERTY ERROR: " + ex.ToString());
                    }
                }
            }
            catch (Exception ex)
            {
                log.AppendLine("GENERAL ERROR: " + ex.ToString());
            }

            File.WriteAllText(path, log.ToString());

            return "Inspection completed. Check E:\\Temp\\EPLAN_StructurePropertyAccess.txt";
        }


        public static string InspectPageNameParts()
        {
            StringBuilder log = new StringBuilder();

            try
            {
                Assembly asm = Assembly.LoadFrom(
                    @"E:\Eplan\Platform\2026.0.3\Bin\Eplan.EplApi.DataModelu.dll"
                );

                Type pageType = asm.GetType(
                    "Eplan.EplApi.DataModel.Page"
                );

                PropertyInfo namePartsProperty =
                    pageType.GetProperty("NameParts");

                log.AppendLine("NAMEPARTS PROPERTY");
                log.AppendLine("Found: " + (namePartsProperty != null));

                if (namePartsProperty == null)
                    throw new Exception("Page.NameParts not found.");

                Type namePartsType = namePartsProperty.PropertyType;

                log.AppendLine("Type: " + namePartsType.FullName);
                log.AppendLine("CanRead: " + namePartsProperty.CanRead);
                log.AppendLine("CanWrite: " + namePartsProperty.CanWrite);

                log.AppendLine("\nCONSTRUCTORS");

                foreach (ConstructorInfo c in namePartsType.GetConstructors())
                    log.AppendLine(c.ToString());

                log.AppendLine("\nPROPERTIES");

                foreach (PropertyInfo p in namePartsType.GetProperties())
                {
                    log.AppendLine(
                        p.Name +
                        " | Type: " + p.PropertyType.Name +
                        " | Read: " + p.CanRead +
                        " | Write: " + p.CanWrite
                    );
                }

                log.AppendLine("\nMETHODS");

                foreach (MethodInfo m in namePartsType.GetMethods())
                {
                    if (m.DeclaringType == namePartsType)
                        log.AppendLine(m.ToString());
                }
            }
            catch (Exception ex)
            {
                log.AppendLine(ex.ToString());
            }

            File.WriteAllText(
                @"E:\Temp\EPLAN_NameParts_Inspection.txt",
                log.ToString()
            );

            return "Inspection completed.";
        }


        public static string TestPageCreation()
        {
            string logPath = @"E:\Temp\EPLAN_PageCreation_Test.txt";
            StringBuilder log = new StringBuilder();

            Action<string> WriteLog = delegate(string message)
            {
                log.AppendLine(message);
                File.WriteAllText(logPath, log.ToString());
            };

            try
            {
                // STEP 1: Load DataModel assembly
                Assembly asm = Assembly.LoadFrom(
                    @"E:\Eplan\Platform\2026.0.3\Bin\Eplan.EplApi.DataModelu.dll"
                );

                WriteLog("1. Assembly loaded SUCCESS");

                // STEP 2: Initialize ProjectManager
                Type managerType = asm.GetType(
                    "Eplan.EplApi.DataModel.ProjectManager"
                );

                object manager = Activator.CreateInstance(managerType);

                managerType.GetProperty("LockProjectByDefault")
                    .SetValue(manager, false, null);

                WriteLog("2. ProjectManager initialized SUCCESS");

                // STEP 3: Get active project
                object project = managerType.GetProperty("CurrentProject")
                    .GetValue(manager, null);

                if (project == null)
                    throw new Exception("No active EPLAN project found.");

                Type projectType = project.GetType();

                string projectName = Convert.ToString(
                    projectType.GetProperty("ProjectName")
                        .GetValue(project, null)
                );

                WriteLog("3. Active project: " + projectName);

                // Safety check: prevent accidental creation in Main_Project
                if (projectName != "EPLAN_PAGE_CREATE_TEST")
                {
                    throw new Exception(
                        "Wrong active project. Open EPLAN_PAGE_CREATE_TEST " +
                        "before running this test. Current project: " +
                        projectName
                    );
                }

                // STEP 4: Create PagePropertyList
                Type listType = asm.GetType(
                    "Eplan.EplApi.DataModel.PagePropertyList"
                );

                object propertyList = Activator.CreateInstance(listType);

                WriteLog("4. PagePropertyList created SUCCESS");

                // STEP 5: Create page name property
                Type idType = asm.GetType(
                    "Eplan.EplApi.DataModel.AnyPropertyId"
                );

                Type valueType = asm.GetType(
                    "Eplan.EplApi.DataModel.PropertyValue"
                );

                object pageNameId = Activator.CreateInstance(idType);

                idType.GetMethod("SetPropertyId").Invoke(
                    pageNameId,
                    new object[] { 11000 }
                );

                object pageNameValue = Activator.CreateInstance(valueType);

                valueType.GetMethod(
                    "Set",
                    new Type[] { typeof(string) }
                ).Invoke(
                    pageNameValue,
                    new object[] { "320" }
                );

                WriteLog("5. Page name prepared: 320");

                // STEP 6: Assign page name to PagePropertyList
                MethodInfo setter = listType.GetMethod(
                    "set_Property",
                    new Type[] { idType, valueType }
                );

                if (setter == null)
                    throw new Exception("PagePropertyList setter not found.");

                setter.Invoke(
                    propertyList,
                    new object[] { pageNameId, pageNameValue }
                );

                WriteLog("6. Page name assigned SUCCESS");

                // STEP 7: Get DocumentType.Circuit
                Type documentType = asm.GetType(
                    "Eplan.EplApi.DataModel.DocumentTypeManager+DocumentType"
                );

                object circuitType = Enum.Parse(
                    documentType,
                    "Circuit"
                );

                WriteLog("7. DocumentType.Circuit selected SUCCESS");

                // STEP 8: Create Page object
                Type pageType = asm.GetType(
                    "Eplan.EplApi.DataModel.Page"
                );

                object page = Activator.CreateInstance(pageType);

                WriteLog("8. Page object created SUCCESS");

                // STEP 9: Find Page.Create method
                MethodInfo createMethod = pageType.GetMethod(
                    "Create",
                    new Type[]
                    {
                        projectType,
                        documentType,
                        listType
                    }
                );

                if (createMethod == null)
                    throw new Exception("Page.Create method not found.");

                WriteLog("9. Page.Create method found SUCCESS");

                // STEP 10: Create page
                createMethod.Invoke(
                    page,
                    new object[]
                    {
                        project,
                        circuitType,
                        propertyList
                    }
                );

                WriteLog("10. Page created SUCCESS");

                // STEP 11: Get NameParts
                PropertyInfo namePartsProperty =
                    pageType.GetProperty("NameParts");

                if (namePartsProperty == null)
                    throw new Exception("Page.NameParts property not found.");

                object nameParts = namePartsProperty.GetValue(page, null);

                WriteLog("11. NameParts retrieved SUCCESS");

                // STEP 12: Prepare NameParts values
                int[] propertyIds =
                {
                    1100,   // DESIGNATION_PLANT
                    1200,   // DESIGNATION_LOCATION
                    11012   // PAGE_COUNTER - verify this ID first
                };

                string[] values =
                {
                    "000",
                    "S1",
                    "320"
                };

                // STEP 13: Assign NameParts
                for (int i = 0; i < propertyIds.Length; i++)
                {
                    object propertyId = Activator.CreateInstance(idType);

                    idType.GetMethod("SetPropertyId").Invoke(
                        propertyId,
                        new object[] { propertyIds[i] }
                    );

                    object propertyValue = Activator.CreateInstance(valueType);

                    valueType.GetMethod(
                        "Set",
                        new Type[] { typeof(string) }
                    ).Invoke(
                        propertyValue,
                        new object[] { values[i] }
                    );

                    setter.Invoke(
                        nameParts,
                        new object[] { propertyId, propertyValue }
                    );

                    WriteLog(
                        "13. Assigned NamePart ID " +
                        propertyIds[i] + " = " + values[i]
                    );
                }

                // STEP 14: Assign NameParts back to Page
                namePartsProperty.SetValue(
                    page,
                    nameParts,
                    null
                );

                WriteLog("14. NameParts assigned back SUCCESS");

                // STEP 15: Read final page identification
                object identifyingName = pageType.GetProperty(
                    "IdentifyingName"
                ).GetValue(page, null);

                WriteLog(
                    "15. Final IdentifyingName: " +
                    Convert.ToString(identifyingName)
                );

                // STEP 16: Read page name
                object finalPageName = pageType.GetProperty(
                    "Name"
                ).GetValue(page, null);

                WriteLog(
                    "16. Final Page Name: " +
                    Convert.ToString(finalPageName)
                );

                WriteLog("--------------------------------");
                WriteLog("PAGE CREATION TEST COMPLETED");

            }
            catch (Exception ex)
            {
                WriteLog("PAGE CREATION TEST FAILED");
                WriteLog(ex.ToString());

                if (ex.InnerException != null)
                {
                    WriteLog("INNER EXCEPTION:");
                    WriteLog(ex.InnerException.ToString());
                }
            }

            return "Test completed. Check E:\\Temp\\EPLAN_PageCreation_Test.txt";
        }


        public static string InspectMultiLangString()
        {
            try
            {
                Assembly asm = Assembly.LoadFrom(
                    @"E:\Eplan\Platform\2026.0.3\Bin\Eplan.EplApi.DataModelu.dll"
                );

                Type type = null;

                foreach (Assembly loadedAsm in AppDomain.CurrentDomain.GetAssemblies())
                {
                    type = loadedAsm.GetType(
                        "Eplan.EplApi.Base.MultiLangString",
                        false
                    );

                    if (type != null)
                        break;
                }

                if (type == null)
                    return "MultiLangString type not found.";

                StringBuilder sb = new StringBuilder();

                sb.AppendLine("MULTILANGSTRING INSPECTION");
                sb.AppendLine("Type: " + type.FullName);

                sb.AppendLine("\nCONSTRUCTORS:");

                foreach (ConstructorInfo c in type.GetConstructors())
                    sb.AppendLine(c.ToString());

                sb.AppendLine("\nMETHODS:");

                foreach (MethodInfo m in type.GetMethods(
                    BindingFlags.Public |
                    BindingFlags.Instance |
                    BindingFlags.Static |
                    BindingFlags.DeclaredOnly))
                {
                    sb.AppendLine(m.ToString());
                }

                return sb.ToString();
            }
            catch (Exception ex)
            {
                return ex.ToString();
            }
        }

        public static string InspectPropertyValueSet()
        {
            try
            {
                Assembly asm = Assembly.LoadFrom(
                    @"E:\Eplan\Platform\2026.0.3\Bin\Eplan.EplApi.DataModelu.dll"
                );

                Type type = asm.GetType(
                    "Eplan.EplApi.DataModel.PropertyValue"
                );

                StringBuilder sb = new StringBuilder();

                sb.AppendLine("PROPERTYVALUE SET OVERLOADS");

                foreach (MethodInfo method in type.GetMethods())
                {
                    if (method.Name == "Set")
                        sb.AppendLine(method.ToString());
                }

                return sb.ToString();
            }
            catch (Exception ex)
            {
                return ex.ToString();
            }
        }

        public static string InspectMultiLangLanguageType()
        {
            try
            {
                Assembly.LoadFrom(
                    @"E:\Eplan\Platform\2026.0.3\Bin\Eplan.EplApi.DataModelu.dll"
                );

                Type multiLangType = null;

                foreach (Assembly a in AppDomain.CurrentDomain.GetAssemblies())
                {
                    multiLangType = a.GetType(
                        "Eplan.EplApi.Base.MultiLangString",
                        false
                    );

                    if (multiLangType != null)
                        break;
                }

                if (multiLangType == null)
                    return "MultiLangString type not found.";

                StringBuilder sb = new StringBuilder();

                sb.AppendLine("LANGUAGE TYPE INSPECTION");
                sb.AppendLine("==============================");

                MethodInfo addString = multiLangType.GetMethod("AddString");

                if (addString == null)
                    return "AddString method not found.";

                ParameterInfo[] parameters =
                    addString.GetParameters();

                foreach (ParameterInfo parameter in parameters)
                {
                    Type parameterType = parameter.ParameterType;

                    sb.AppendLine();
                    sb.AppendLine("Parameter: " + parameter.Name);
                    sb.AppendLine("Type FullName: " + parameterType.FullName);
                    sb.AppendLine("Assembly: " +
                        parameterType.Assembly.FullName);
                    sb.AppendLine("Is Enum: " + parameterType.IsEnum);

                    if (parameterType.IsEnum)
                    {
                        sb.AppendLine("Enum Values:");

                        foreach (string name in
                            Enum.GetNames(parameterType))
                        {
                            sb.AppendLine("  " + name);
                        }
                    }
                }

                return sb.ToString();
            }
            catch (Exception ex)
            {
                return ex.ToString();
            }
        }


        public static string InspectCreatedPageDescription()
        {
            try
            {
                Assembly asm = Assembly.LoadFrom(
                    @"E:\Eplan\Platform\2026.0.3\Bin\Eplan.EplApi.DataModelu.dll"
                );

                Type managerType = asm.GetType(
                    "Eplan.EplApi.DataModel.ProjectManager");

                object manager = Activator.CreateInstance(managerType);

                managerType.GetProperty("LockProjectByDefault")
                    .SetValue(manager, false, null);

                object project = managerType.GetProperty("CurrentProject")
                    .GetValue(manager, null);

                Type pagePropertyListType = asm.GetType(
                    "Eplan.EplApi.DataModel.PagePropertyList");

                Type anyPropertyIdType = asm.GetType(
                    "Eplan.EplApi.DataModel.AnyPropertyId");

                PropertyInfo pagesProperty =
                    project.GetType().GetProperty("Pages");

                object pages = pagesProperty.GetValue(project, null);

                StringBuilder sb = new StringBuilder();

                sb.AppendLine("PAGE DESCRIPTION READBACK");
                sb.AppendLine("==============================");

                foreach (object page in
                    (System.Collections.IEnumerable)pages)
                {
                    string identifyingName = Convert.ToString(
                        page.GetType().GetProperty("IdentifyingName")
                            .GetValue(page, null));

                    if (identifyingName != "=000+S1/005")
                        continue;

                    sb.AppendLine("Page: " + identifyingName);

                    object pagePropertyList =
                        Activator.CreateInstance(
                            pagePropertyListType,
                            new object[] { page });

                    object propertyId =
                        Activator.CreateInstance(anyPropertyIdType);

                    anyPropertyIdType.GetMethod("SetPropertyId")
                        .Invoke(propertyId, new object[] { 11011 });

                    MethodInfo getProperty =
                        pagePropertyListType.GetMethod(
                            "get_Property",
                            new Type[] { anyPropertyIdType });

                    if (getProperty == null)
                        throw new Exception("get_Property method not found.");

                    object value = getProperty.Invoke(
                        pagePropertyList,
                        new object[] { propertyId });

                    sb.AppendLine("Property ID: 11011");

                    if (value == null)
                    {
                        sb.AppendLine("Value: NULL");
                    }
                    else
                    {
                        sb.AppendLine(
                            "Display value: " +
                            value.GetType().GetMethod("GetDisplayString")
                                .Invoke(value, null));

                        sb.AppendLine(
                            "PropertyValue type: " + value.GetType().FullName);
                    }

                    return sb.ToString();
                }

                return sb.AppendLine(
                    "Page =000+S1/004 not found.").ToString();
            }
            catch (Exception ex)
            {
                return ex.ToString();
            }
        }




    }
}

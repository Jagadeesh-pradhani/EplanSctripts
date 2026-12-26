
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




        public static string InspectCurrentProject()
        {
            try
            {
                Assembly asm = Assembly.LoadFrom(
                    @"E:\Eplan\Platform\2026.0.3\Bin\Eplan.EplApi.DataModelu.dll"
                );

                StringBuilder sb = new StringBuilder();

                Type managerType = asm.GetType(
                    "Eplan.EplApi.DataModel.ProjectManager"
                );

                object manager = Activator.CreateInstance(managerType);

                PropertyInfo currentProjectProperty =
                    managerType.GetProperty("CurrentProject");

                object project = currentProjectProperty.GetValue(manager, null);

                if (project == null)
                    return "No current project found.";

                Type projectType = project.GetType();

                sb.AppendLine("CURRENT PROJECT");
                sb.AppendLine("------------------------");

                string[] projectProperties =
                {
                    "ProjectName",
                    "ProjectFullName",
                    "ProjectDirectoryPath",
                    "IsOpen",
                    "IsLocked",
                    "IsReadOnly"
                };

                foreach (string name in projectProperties)
                {
                    PropertyInfo p = projectType.GetProperty(name);

                    if (p != null)
                    {
                        object value = p.GetValue(project, null);
                        sb.AppendLine(name + ": " + value);
                    }
                }

                sb.AppendLine();
                sb.AppendLine("EXISTING PAGES");
                sb.AppendLine("------------------------");

                Array pages = (Array)projectType
                    .GetProperty("Pages")
                    .GetValue(project, null);

                sb.AppendLine("Page count: " + pages.Length);

                foreach (object page in pages)
                {
                    sb.AppendLine();

                    Type pageType = page.GetType();

                    sb.AppendLine("Page type: " + pageType.FullName);

                    foreach (PropertyInfo p in pageType.GetProperties(
                        BindingFlags.Public |
                        BindingFlags.Instance))
                    {
                        if (p.Name == "Properties" ||
                            p.Name == "Name" ||
                            p.Name == "PageName")
                        {
                            try
                            {
                                object value = p.GetValue(page, null);
                                sb.AppendLine(p.Name + ": " + value);
                            }
                            catch
                            {
                                sb.AppendLine(p.Name + ": <read failed>");
                            }
                        }
                    }
                }

                string path = @"E:\Temp\EPLAN_CurrentProject.txt";

                File.WriteAllText(path, sb.ToString());

                return "Inspection completed.\n" + path;
            }
            catch (Exception ex)
            {
                return ex.ToString();
            }
        }


    }
}

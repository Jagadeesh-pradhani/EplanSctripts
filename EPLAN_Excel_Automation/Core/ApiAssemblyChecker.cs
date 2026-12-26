
namespace EplanExcelAutomation
{
    public static class ApiAssemblyChecker
    {
        public static string CheckDataModel()
        {
            try
            {
                string dllPath =
                    @"C:\Program Files\Eplan\Platform\2025.0.3\Bin\Eplan.EplApi.DataModelu.dll";

                Assembly assembly =
                    Assembly.LoadFrom(dllPath);

                Type pageType = assembly.GetType(
                    "Eplan.EplApi.DataModel.Page",
                    true
                );

                return
                    "DATAMODEL TEST SUCCESSFUL\n\n" +
                    "Assembly: " + assembly.FullName + "\n\n" +
                    "Page class: " + pageType.FullName + "\n\n" +
                    "Location: " + assembly.Location;
            }
            catch (Exception ex)
            {
                return
                    "DATAMODEL TEST FAILED\n\n" +
                    ex.ToString();
            }
        }
    }
}

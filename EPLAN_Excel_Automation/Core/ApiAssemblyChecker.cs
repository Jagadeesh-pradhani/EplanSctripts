
namespace EplanExcelAutomation
{
    public static class ApiAssemblyChecker
    {
        public static string CheckDataModel()
        {
            string assemblyName =
                "Eplan.EplApi.DataModelu";

            try
            {
                System.Reflection.Assembly assembly =
                    System.Reflection.Assembly.Load(
                        assemblyName
                    );

                return
                    "DATAMODEL ASSEMBLY LOADED SUCCESSFULLY\n\n" +
                    "Assembly: " + assembly.FullName + "\n" +
                    "Location: " + assembly.Location;
            }
            catch (Exception ex)
            {
                return
                    "DATAMODEL ASSEMBLY LOAD FAILED\n\n" +
                    ex.ToString();
            }
        }
    }
}

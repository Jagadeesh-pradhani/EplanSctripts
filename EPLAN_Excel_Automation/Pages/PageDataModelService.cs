
namespace EplanExcelAutomation
{
    public static class PageDataModelService
    {
        public static string CreateTestPage()
        {
            // Get the currently open EPLAN project
            Eplan.EplApi.DataModel.ProjectManager manager =
                new Eplan.EplApi.DataModel.ProjectManager();

            Eplan.EplApi.DataModel.Project project =
                manager.CurrentProject;

            if (project == null)
                throw new Exception("No EPLAN project is open.");

            // Define page identification properties
            Eplan.EplApi.DataModel.PagePropertyList pageProperties =
                new Eplan.EplApi.DataModel.PagePropertyList();

            // Example structure identifier
            pageProperties.DESIGNATION_PLANT = "P1";

            // Page number
            pageProperties.PAGE_COUNTER = 901;

            // Create page object
            Eplan.EplApi.DataModel.Page page =
                new Eplan.EplApi.DataModel.Page();

            page.Create(
                project,
                Eplan.EplApi.DataModel.DocumentTypeManager.DocumentType.Circuit,
                pageProperties
            );

            // Set page description after creation
            page.Properties.PAGE_NOMINATIOMN = "API Test Page";

            return "Page created successfully.\n" +
                   "Page number: 901\n" +
                   "Description: API Test Page";
        }
    }
}

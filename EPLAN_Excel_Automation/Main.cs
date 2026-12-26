

namespace EplanExcelAutomation
{
    public class Main
    {
        [DeclareAction("ProjUpdateInfoFromExcel")]
        public void ProjUpdateInfoFromExcel()
        {
            try
            {
                string excelPath = ExcelFileSelector.SelectFile();

                if (string.IsNullOrEmpty(excelPath))
                    return;

                Dictionary<string, string> projectData =
                    ExcelReader.ReadProjectInfo(excelPath);

                ProjectInfoService.Update(projectData);

                MessageBox.Show(
                    "Project information updated successfully.",
                    "EPLAN Excel Automation",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Information);
            }
            catch (Exception ex)
            {
                MessageBox.Show(
                    ex.ToString(),
                    "EPLAN Automation Error",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Error);
            }
        }


        [DeclareAction("ProjValidatePageListFromExcel")]
        public void ProjValidatePageListFromExcel()
        {
            try
            {
                string excelPath = ExcelFileSelector.SelectFile();

                if (String.IsNullOrEmpty(excelPath))
                    return;

                string report =
                    PageListService.Validate(excelPath);

                MessageBox.Show(
                    report,
                    "EPLAN Page List Validation",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Information);
            }
            catch (Exception ex)
            {
                MessageBox.Show(
                    ex.ToString(),
                    "EPLAN Page List Error",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Error);
            }
        }

        [DeclareAction("TestPageNewAction")]
        public void TestPageNewAction()
        {
            try
            {
                ActionCallingContext context =
                    new ActionCallingContext();

                bool result =
                    new CommandLineInterpreter().Execute(
                        "XPageNewDialogShow",
                        context
                    );

                MessageBox.Show(
                    "Action result: " + result,
                    "Page Creation Test"
                );
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.ToString());
            }
        }




        // [DeclareAction("CheckDataModelAssembly")]
        // public void CheckDataModelAssembly()
        // {
        //     try
        //     {
        //         MessageBox.Show(
        //             ApiAssemblyChecker.CheckDataModel(),
        //             "DataModel Assembly Test",
        //             MessageBoxButtons.OK,
        //             MessageBoxIcon.Information
        //         );
        //     }
        //     catch (Exception ex)
        //     {
        //         MessageBox.Show(ex.ToString());
        //     }
        // }


        [DeclareAction("InspectPageDataModelAPI")]
        public void InspectPageDataModelAPI()
        {
            try
            {
                string report = ApiAssemblyChecker.InspectPageAPI();

                MessageBox.Show(
                    report,
                    "EPLAN DataModel API Inspection",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Information
                );
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.ToString());
            }
        }


        // [DeclareAction("InspectPageProperties")]
        // public void InspectPageProperties()
        // {
        //     try
        //     {
        //         MessageBox.Show("Starting inspection");

        //         string result =
        //             ApiAssemblyChecker.InspectPageProperties();

        //         MessageBox.Show(
        //             result,
        //             "DataModel Inspection"
        //         );
        //     }
        //     catch (Exception ex)
        //     {
        //         MessageBox.Show(ex.ToString());
        //     }
        // }



        [DeclareAction("InspectCurrentProject")]
        public void InspectCurrentProject()
        {
            MessageBox.Show(
                ApiAssemblyChecker.InspectCurrentProject(),
                "Current Project Inspection"
            );
        }

        [DeclareAction("InspectExistingPageProperties")]
        public void InspectExistingPageProperties()
        {
            MessageBox.Show(
                ApiAssemblyChecker.InspectExistingPageProperties(),
                "Page Property Inspection"
            );
        }

        [DeclareAction("InspectPagePropertyIds")]
        public void InspectPagePropertyIds()
        {
            MessageBox.Show(
                ApiAssemblyChecker.InspectPagePropertyIds(),
                "Page Property IDs"
            );
        }

        [DeclareAction("TestPagePropertyList")]
        public void TestPagePropertyList()
        {
            MessageBox.Show(
                ApiAssemblyChecker.TestPagePropertyList(),
                "Page Property List Test"
            );
        }

        [DeclareAction("TestPageCreation")]
        public void TestPageCreation()
        {
            try
            {
                string result = ApiAssemblyChecker.TestPageCreation();

                MessageBox.Show(
                    result,
                    "EPLAN Page Creation Test",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Information
                );
            }
            catch (Exception ex)
            {
                MessageBox.Show(
                    ex.ToString(),
                    "Page Creation Error",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Error
                );
            }
        }


        [DeclareAction("InspectStructurePropertyAccess")]
        public void InspectStructurePropertyAccess()
        {
            MessageBox.Show(
                ApiAssemblyChecker.InspectStructurePropertyAccess(),
                "Structure Property Inspection"
            );
        }

        [DeclareAction("InspectPageNameParts")]
        public void InspectPageNameParts()
        {
            MessageBox.Show(
                ApiAssemblyChecker.InspectPageNameParts(),
                "Page NameParts Inspection"
            );
        }


        [DeclareAction("ProjCreatePagesFromExcel")]
        public void ProjCreatePagesFromExcel()
        {
            try
            {
                string excelPath = ExcelFileSelector.SelectFile();

                if (String.IsNullOrWhiteSpace(excelPath))
                    return;

                // Validate before creating anything
                string validation =
                    PageListService.Validate(excelPath);

                if (!validation.Contains("VALIDATION PASSED"))
                {
                    MessageBox.Show(
                        validation,
                        "Page List Validation",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Warning);

                    return;
                }

                // Create selected pages
                string result =
                    PageCreationService.CreatePages(excelPath);

                MessageBox.Show(
                    result,
                    "EPLAN Bulk Page Creation",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Information);
            }
            catch (Exception ex)
            {
                Exception actualException = ex;

                while (actualException.InnerException != null)
                    actualException = actualException.InnerException;

                MessageBox.Show(
                    "PAGE CREATION ERROR\n\n" +
                    "Exception Type: " +
                    actualException.GetType().FullName +
                    "\n\nMessage:\n" +
                    actualException.Message +
                    "\n\nStack Trace:\n" +
                    actualException.StackTrace,
                    "EPLAN Automation Error",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Error
                );
            }
        }


        [DeclareAction("ProjInspectMultiLangString")]
        public void ProjInspectMultiLangString()
        {
            try
            {
                string result =
                    ApiAssemblyChecker.InspectMultiLangString();

                MessageBox.Show(
                    result,
                    "MultiLangString Inspection",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Information
                );
            }
            catch (Exception ex)
            {
                MessageBox.Show(
                    ex.ToString(),
                    "MultiLangString Inspection Error",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Error
                );
            }
        }


        [DeclareAction("ProjInspectPropertyValueSet")]
        public void ProjInspectPropertyValueSet()
        {
            MessageBox.Show(
                ApiAssemblyChecker.InspectPropertyValueSet(),
                "PropertyValue Set Inspection"
            );
        }

        [DeclareAction("ProjInspectLanguageType")]
        public void ProjInspectLanguageType()
        {
            try
            {
                MessageBox.Show(
                    ApiAssemblyChecker.InspectMultiLangLanguageType(),
                    "EPLAN Language Type Inspection",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Information
                );
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.ToString());
            }
        }

        [DeclareAction("ProjInspectCreatedPageDescription")]
        public void ProjInspectCreatedPageDescription()
        {
            try
            {
                MessageBox.Show(
                    ApiAssemblyChecker.InspectCreatedPageDescription(),
                    "Page Description Readback",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Information
                );
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.ToString());
            }
        }



    }
}

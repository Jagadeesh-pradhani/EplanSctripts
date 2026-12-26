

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


        [DeclareAction("TestDataModelPageCreation")]
        public void TestDataModelPageCreation()
        {
            try
            {
                string result =
                    PageDataModelService.CreateTestPage();

                MessageBox.Show(
                    result,
                    "EPLAN DataModel Test",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Information
                );
            }
            catch (Exception ex)
            {
                MessageBox.Show(
                    ex.ToString(),
                    "DataModel Error",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Error
                );
            }
        }


        [DeclareAction("CheckDataModelAssembly")]
        public void CheckDataModelAssembly()
        {
            try
            {
                string result =
                    ApiAssemblyChecker.CheckDataModel();

                MessageBox.Show(
                    result,
                    "EPLAN DataModel Assembly Check",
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

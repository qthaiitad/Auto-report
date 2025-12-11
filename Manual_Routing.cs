using Aspose.Cells;
using System;
using System.IO;
using System.Linq;
using System.Windows.Forms;

namespace Automation
{
    class Manual_Routing
    {
        public void Route(String Id_Report)
        {
                Init_Manual Init_Manual = new Init_Manual();
                Init_Manual.Initialize(int.Parse(Id_Report));

                Run_SingleReport(Id_Report);
        }

        
        public void Run_SingleReport(String Id_Report)
        {            
            File.Copy(Public_Variable.S_TemplateExcel_Path, Public_Variable.S_Extract_Path, true);
            Public_Variable.E_Package = new Aspose.Cells.Workbook(Public_Variable.S_Extract_Path);
            Public_Variable.E_Package_Template = new Aspose.Cells.Workbook(Public_Variable.S_TemplateExcel_Path);

            /*
            List<Thread> workerThreads          = new List<Thread>();
            int real_Sheet                      = 0;
            foreach (Public_Variable.ST_ExcelSheet Sheet in Public_Variable.SheetItems)
                if (!string.IsNullOrEmpty(Sheet.SheetStoredProcedure))
                {
                    real_Sheet++;
                    Thread thread = new Thread(() => Write_Excel(Sheet));
                    workerThreads.Add(thread);
                    thread.Start();
                }

            foreach (Thread thread in workerThreads)
                thread.Join();
            */

            // single thread solution
            foreach (Public_Variable.ST_ExcelSheet Sheet in Public_Variable.SheetItems)
                if (!string.IsNullOrEmpty(Sheet.SheetStoredProcedure))
                    Write_Excel(Sheet);

            Save_File(Public_Variable.S_Extract_Path);
            System.Diagnostics.Process.Start(Public_Variable.S_Extract_Path); // open file

        }
        


        public void Write_Excel(Public_Variable.ST_ExcelSheet Sheet, string Filter_Code = null, string Filter_Name = null)
        {
            try
            {
                Write_Sheet Write_Sheet = new Write_Sheet(Sheet.SheetNum);
                Write_Sheet.read_Template();
                Write_Sheet.query_ManualData(Sheet.SheetStoredProcedure);
                Write_Sheet.write_Statistic();
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.ToString());
            }
        }

        public void Save_File(String S_Extract_Path)
        {
            foreach (Public_Variable.ST_ExcelSheet Sheet in Public_Variable.SheetItems)
            {
                if (Sheet.SheetFormat != null && Sheet.SheetFormat.Equals("PASTEVALUE"))
                {
                    Public_Variable.E_Package.Worksheets[Sheet.SheetNum].CalculateFormula(true, true, null);
                    Aspose.Cells.Range Destination = Public_Variable.E_Package.Worksheets[Sheet.SheetNum].Cells.CreateRange(0, 0, 3000, 200);
                    Destination.CopyValue(Destination);
                }
                
                if(Sheet.SheetPrintArea == "X" || Sheet.SheetPrintArea == "x")
                    Public_Variable.E_Package.Worksheets[Sheet.SheetNum].PageSetup.PrintArea = "Print_Area_" + Sheet.SheetNum;
            }

            foreach (Public_Variable.ST_ExcelSheet Sheet in Public_Variable.SheetItems)
                if (Sheet.SheetFormat != null && Sheet.SheetFormat.Equals("DELETE"))
                    Public_Variable.E_Package.Worksheets.RemoveAt(Sheet.SheetNum);
            Public_Variable.E_Package.Save(S_Extract_Path);


            OfficeOpenXml.ExcelPackage E_Temp_Package = new OfficeOpenXml.ExcelPackage(new System.IO.FileInfo(S_Extract_Path));

            if(E_Temp_Package.Workbook.Worksheets.Last().Name.Contains("Evaluation"))
                E_Temp_Package.Workbook.Worksheets.Delete(E_Temp_Package.Workbook.Worksheets.Last().Index); // remove watermark
            if (E_Temp_Package.Workbook.Worksheets.Last().Name.Contains("Evaluation"))
                E_Temp_Package.Workbook.Worksheets.Delete(E_Temp_Package.Workbook.Worksheets.Last().Index); // remove watermark
            E_Temp_Package.Workbook.Worksheets[1].Select(); // open at 1st sheet
            E_Temp_Package.Save();

        }
        
    }
}

using Aspose.Cells;
using System;
using System.Collections.Generic;
using System.Data;
using System.IO;
using System.Linq;
using System.Threading;
using System.Windows.Forms;

namespace Automation
{
    class Automation_Routing
    {
        public void Route(String Id_Report, bool Is_Email, Boolean Is_ShowMessage)
        { 
            Init_Automation Init_Automation = new Init_Automation();
            Init_Automation.Initialize(int.Parse(Id_Report));

            if (Public_Variable.I_BatchReport != 1)
                Run_SingleReport(Id_Report, Is_Email, Is_ShowMessage);
            else
                Run_BatchReport(Id_Report, Is_Email, Is_ShowMessage);
        }

        public void Run_SingleReport(String Id_Report, Boolean Is_Email, Boolean Is_UIStart)
        {            
            // create extract file and open it
            Public_Variable.E_Package = new Workbook(Public_Variable.S_TemplateExcel_Path);
            Public_Variable.E_Package.Save(Public_Variable.S_Extract_Path);
            Public_Variable.E_Package = new Workbook(Public_Variable.S_Extract_Path);
            Public_Variable.E_Package_Template = new Workbook(Public_Variable.S_TemplateExcel_Path);

            /* multi threads solution 
            List<Thread> workerThreads = new List<Thread>();
            int real_Sheet = 0;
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
            if (Is_Email == true && Public_Variable.I_SendEmail == 1)
            {
                Send_Email Send_Email = new Send_Email();
                Send_Email.Send_SingleReport();
                if (Is_UIStart)
                    MessageBox.Show("Send Successful");
                Send_Email.SMTP_Dispose();
            }
            else if (!Is_UIStart)
            {

            }
            else
                System.Diagnostics.Process.Start(Public_Variable.S_Extract_Path); // open file
        }

        public void Run_BatchReport(String Id_Report, Boolean Is_Email, Boolean Is_ShowMessage)
        {
            Public_Variable.E_Package_Template = new Workbook(Public_Variable.S_TemplateExcel_Path);
            System.Data.DataTable DT_Distinct = Public_Variable.DT_EmailBatch.DefaultView.ToTable(true, "Filter_Code", "Filter_Name");
            Send_Email Send_Email = new Send_Email();

            foreach (DataRow DataRow in DT_Distinct.Rows)
            {
                System.IO.Directory.CreateDirectory(Public_Variable.S_Folder_Path + @"\\Extract\\" + DataRow["Filter_Name"]);           
                // create extract
                String S_Extract_Path                   = Public_Variable.S_Folder_Path + @"\\Extract\\" + DataRow["Filter_Name"] + "\\" + Public_Variable.D_Start_CurrentDate.Year + Public_Variable.D_Start_CurrentDate.ToString("MM") + Public_Variable.D_Start_CurrentDate.ToString("dd") + "_" + DataRow["Filter_Name"] + "_" + Public_Variable.S_ReportName + ".xlsx";
                File.Copy(Public_Variable.S_TemplateExcel_Path, S_Extract_Path,true);

                Public_Variable.E_Package = new Workbook(S_Extract_Path);
                int real_Sheet = 0;
                foreach (Public_Variable.ST_ExcelSheet Sheet in Public_Variable.SheetItems)
                    if (!string.IsNullOrEmpty(Sheet.SheetStoredProcedure))
                    {
                        real_Sheet++;
                        Write_Excel(Sheet, DataRow["Filter_Code"].ToString(), DataRow["Filter_Name"].ToString());
                    }

                Save_File(S_Extract_Path);

                if (Is_Email & Public_Variable.I_SendEmail == 1)
                {                    
                    Send_Email.Send_BatchReport(S_Extract_Path, DataRow["Filter_Code"].ToString(), DataRow["Filter_Name"].ToString());                    
                }
            }

            Send_Email.SMTP_Dispose();
            if (Is_ShowMessage)
                MessageBox.Show("Task Successful");
        }


        public void Write_Excel(Public_Variable.ST_ExcelSheet Sheet, string Filter_Code = null, string Filter_Name = null)
        {
            //try           // only catch exception when multi thread
            //{
                Write_Sheet Write_Sheet = new Write_Sheet(Sheet.SheetNum);
                Write_Sheet.read_Template();
                Write_Sheet.query_AutomationData(Sheet.SheetStoredProcedure, Sheet.SheetType, Filter_Code, Filter_Name);

                Write_Sheet.write_Statistic();
            //}
            //catch (Exception Ex)
            //{
            //    Notepad Notepad = new Notepad();
            //    Notepad.write_LogError(Ex);
            //}
        }

        public void Save_File(String S_Extract_Path)
        {
            foreach (Public_Variable.ST_ExcelSheet Sheet in Public_Variable.SheetItems)
            {
                if (Sheet.SheetFormat != null && Sheet.SheetFormat.Equals("PASTEVALUE"))
                {
                    Public_Variable.E_Package.Worksheets[Sheet.SheetNum].CalculateFormula(true, true, null);
                    Range Destination = Public_Variable.E_Package.Worksheets[Sheet.SheetNum].Cells.CreateRange(0, 0, 3000, 200);
                    Destination.CopyValue(Destination);
                }
                
                if(Sheet.SheetPrintArea == "X" || Sheet.SheetPrintArea == "x")
                    Public_Variable.E_Package.Worksheets[Sheet.SheetNum].PageSetup.PrintArea = "Print_Area_" + Sheet.SheetNum;
            }

            foreach (Public_Variable.ST_ExcelSheet Sheet in Public_Variable.SheetItems)
                if (Sheet.SheetFormat != null && Sheet.SheetFormat.Equals("DELETE"))
                    Public_Variable.E_Package.Worksheets.RemoveAt(Sheet.SheetNum);

            Public_Variable.E_Package.Save(S_Extract_Path);            

            if (Public_Variable.I_BigFile != 1)
            {
                OfficeOpenXml.ExcelPackage E_Temp_Package = new OfficeOpenXml.ExcelPackage(new System.IO.FileInfo(S_Extract_Path));

                if (E_Temp_Package.Workbook.Worksheets.Last().Name.Contains("Evaluation"))
                    E_Temp_Package.Workbook.Worksheets.Delete(E_Temp_Package.Workbook.Worksheets.Last().Index); // remove watermark
                if (E_Temp_Package.Workbook.Worksheets.Last().Name.Contains("Evaluation"))
                    E_Temp_Package.Workbook.Worksheets.Delete(E_Temp_Package.Workbook.Worksheets.Last().Index); // remove watermark
                E_Temp_Package.Workbook.Worksheets[1].Select(); // open at 1st sheet
                E_Temp_Package.Save();
            }
        }
    }
}

using System;
using System.Collections.Generic;
using Aspose.Cells;
using System.Configuration;

namespace Automation
{
    static class Public_Variable
    {

        static public String S_ApplicationType = ConfigurationManager.AppSettings["ApplicationType"];

        static public DateTime D_Start_CurrentYear, D_End_CurrentYear,
                                    D_Start_CurrentMonth, D_End_CurrentMonth,
                                    D_Start_CurrentDate, D_End_CurrentDate,
                                    D_Start_LastYear, D_End_LastYear,
                                    D_Start_MonthLastYear, D_End_Month_LastYear;

        static public String S_Connection = System.Configuration.ConfigurationManager.ConnectionStrings["IBMS"].ConnectionString.Replace("fakepassword", "Gic@dashboard");
        static public String S_CurrentYear, S_CurrentMonth, S_CurrentDate,
                                    S_LastYear, S_MonthLastYear;

        static public String S_ReportName, S_InitSPName, S_EmailContent;
        static public String S_Folder_Path, S_TemplateExcel_Path, S_LogFile_Path, S_Batch_Path, S_EmailTO_Path, S_EmailBCC_Path, S_Extract_Path;
        static public String[] S_EmailTo, S_EmailBCC;

        static public int I_SendEmail = 0, I_BatchReport = 0, I_Template_RowColEnd = 30, I_BigFile = 0;

        static public List<Public_Variable.ST_Variable> DateItems = new List<Public_Variable.ST_Variable>();
        static public List<Public_Variable.ST_Variable> ManualItems = new List<Public_Variable.ST_Variable>();
        static public List<Public_Variable.ST_LayoutItem> RadioGroupItems = new List<Public_Variable.ST_LayoutItem>();
        static public List<ST_ExcelSheet> SheetItems = new List<ST_ExcelSheet>();
        static public System.Data.DataTable DT_EmailBatch = new System.Data.DataTable();

        static public Workbook E_Package, E_Package_Template;

        public struct ST_Variable
        {
            public string VariableName { get; set; }
            public dynamic VariableValue { get; set; }
            public int VariableCount { get; set; }
            public int Column { get; set; } // number
            public int Row { get; set; } // number
            public string VaiableNote { get; set; } // note or string value
        }

        public struct ST_LayoutItem
        {
            public string ItemLabel { get; set; }
            public string ItemName { get; set; }
            public string ItemText { get; set; }
            public string ItemDefaultValue { get; set; }
            public string GroupBoxControl { get; set; }
        }

        public struct ST_ExcelSheet
        {
            public int SheetNum { get; set; }
            public string SheetStoredProcedure { get; set; }
            public string SheetType { get; set; }
            public string SheetFormat { get; set; }
            public string SheetPrintArea { get; set; }
        }
    }
}

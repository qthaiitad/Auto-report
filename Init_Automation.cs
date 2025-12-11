using System;
using System.Collections.Generic;
using System.Data;
using System.Data.SqlClient;

namespace Automation
{
    class Init_Automation
    {
        Notepad Notepad = new Notepad();
        private const string S_SPName = "Z_AUTO_REPORTLIST";
        private DataSet DS_ReportList = new DataSet();
        private DataTable DT_ReportList = new DataTable();

        public void Initialize(int Id_Report)
        {
            Init_Date();
            Init_ColumnDate();
            Get_ReportInfo(Id_Report);

            MessageBox.show(Public_Variable.S_InitSPName);

            if(!String.IsNullOrEmpty(Public_Variable.S_InitSPName))
                Run_InitStoredProcedure();

            Notepad.read_EmailRecipient();
            if (Public_Variable.I_BatchReport == 1)
                Notepad.read_EmailBatch();
        }

        public void Init_Date()
        {
            // get current date // yesterday date
            Public_Variable.D_Start_CurrentDate     = DateTime.Now.AddDays(-1).Date;
            Public_Variable.D_End_CurrentDate       = DateTime.Now.Date;
            Public_Variable.S_CurrentDate           = Public_Variable.D_Start_CurrentDate.Day + "/" + Public_Variable.D_Start_CurrentDate.Month + "/" + Public_Variable.D_Start_CurrentDate.Year;

            // get current month
            Public_Variable.D_Start_CurrentMonth    = new DateTime(Public_Variable.D_Start_CurrentDate.Year, Public_Variable.D_Start_CurrentDate.Month, 1);
            Public_Variable.D_End_CurrentMonth      = Public_Variable.D_End_CurrentDate;
            Public_Variable.S_CurrentMonth          = Public_Variable.D_Start_CurrentMonth.Month + "/" + Public_Variable.D_Start_CurrentMonth.Year;

            // get current year
            Public_Variable.D_Start_CurrentYear     = new DateTime(Public_Variable.D_Start_CurrentDate.Year, 1, 1);
            Public_Variable.D_End_CurrentYear       = Public_Variable.D_End_CurrentDate;
            Public_Variable.S_CurrentYear           = "" + Public_Variable.D_Start_CurrentYear.Year;


            // get last year
            Public_Variable.D_Start_LastYear        = Public_Variable.D_Start_CurrentYear.AddYears(-1);
            Public_Variable.D_End_LastYear          = (Public_Variable.D_Start_CurrentMonth.AddMonths(1)).AddYears(-1);
            Public_Variable.S_LastYear              = "" + Public_Variable.D_Start_LastYear.Year;

            // get month last year
            Public_Variable.D_Start_MonthLastYear   = new DateTime(Public_Variable.D_Start_CurrentMonth.Year - 1, Public_Variable.D_Start_CurrentMonth.Month, 1);
            Public_Variable.D_End_Month_LastYear    = Public_Variable.D_Start_MonthLastYear.AddMonths(1);
            Public_Variable.S_MonthLastYear         = Public_Variable.D_Start_MonthLastYear.Month + "/" + Public_Variable.D_Start_MonthLastYear.Year;
        }

        public void Init_ColumnDate()
        {
            Public_Variable.DateItems               = new List<Public_Variable.ST_Variable>();
            Public_Variable.ST_Variable data        = new Public_Variable.ST_Variable(); // recreate
            data.VariableName                       = "currentdate";
            data.VaiableNote                        = Public_Variable.S_CurrentDate;
            Public_Variable.DateItems.Add(data);

            data                                    = new Public_Variable.ST_Variable();
            data.VariableName                       = "currentmonth";
            data.VaiableNote                        = Public_Variable.S_CurrentMonth;
            Public_Variable.DateItems.Add(data);

            data                                    = new Public_Variable.ST_Variable();
            data.VariableName                       = "currentyear";
            data.VaiableNote                        = Public_Variable.S_CurrentYear;
            Public_Variable.DateItems.Add(data);

            data                                    = new Public_Variable.ST_Variable();
            data.VariableName                       = "monthlastyear";
            data.VaiableNote                        = Public_Variable.S_MonthLastYear;
            Public_Variable.DateItems.Add(data);

            data                                    = new Public_Variable.ST_Variable();
            data.VariableName                       = "lastyear";
            data.VaiableNote                        = Public_Variable.S_LastYear;
            Public_Variable.DateItems.Add(data);
        }
    
        public void Get_ReportInfo(int Id_Report)
        {
            using (SqlConnection SqlConnection = new SqlConnection(Public_Variable.S_Connection))
                using (SqlDataAdapter SqlDataAdapter = new SqlDataAdapter())
                {
                    SqlDataAdapter.SelectCommand = new SqlCommand(S_SPName, SqlConnection);
                    SqlDataAdapter.SelectCommand.CommandType = CommandType.StoredProcedure;
                    SqlDataAdapter.SelectCommand.Parameters.Add(new SqlParameter("@REPORT_ID", Id_Report));
                    SqlDataAdapter.Fill(DS_ReportList, "data");
                    DT_ReportList = DS_ReportList.Tables["data"];
                }

            Init_ReportInfo(DT_ReportList.Rows[0]);            
        }

        public void Init_ReportInfo(DataRow ReportList)
        {
            Public_Variable.S_ReportName            = ReportList["Report_Name"].ToString();
            Public_Variable.S_InitSPName            = ReportList["SP_Init"].ToString();
            Public_Variable.I_SendEmail             = (int) ReportList["Is_SendEmail"];
            Public_Variable.I_BatchReport           = (int) ReportList["Is_BatchReport"];
            Public_Variable.I_Template_RowColEnd    = (int)ReportList["Template_RowColEnd"];
            Public_Variable.I_BigFile               = (int)ReportList["Is_BigFile"];
            Public_Variable.S_EmailContent          = ReportList["Email_Content"].ToString();
            Public_Variable.S_Folder_Path           = ReportList["Folder_Path"].ToString();
            Public_Variable.S_Batch_Path            = ReportList["Folder_Path"].ToString() + @"\\Config\Batch.txt";
            Public_Variable.S_TemplateExcel_Path    = ReportList["Folder_Path"].ToString() + @"\\Config\\Template.xlsx";
            Public_Variable.S_EmailTO_Path          = ReportList["Folder_Path"].ToString() + @"\\Config\Email.txt";
            Public_Variable.S_EmailBCC_Path         = ReportList["Folder_Path"].ToString() + @"\\Config\Email_BCC.txt";
            Public_Variable.S_LogFile_Path          = ReportList["Folder_Path"].ToString() + @"\\Log\\Log.txt";
            Public_Variable.S_Extract_Path          = ReportList["Folder_Path"].ToString() + @"\\Extract\\" + Public_Variable.D_Start_CurrentDate.Year + Public_Variable.D_Start_CurrentDate.ToString("MM") + Public_Variable.D_Start_CurrentDate.ToString("dd") + "_" + Public_Variable.S_ReportName + ".xlsx";

            Public_Variable.SheetItems              = new List<Public_Variable.ST_ExcelSheet>();     // recreate
            Public_Variable.ST_ExcelSheet Sheet     = new Public_Variable.ST_ExcelSheet();

            Sheet.SheetNum                          = 0;
            Sheet.SheetStoredProcedure              = ReportList["SP_FirstSheetName"].ToString();
            Sheet.SheetType                         = ReportList["Type_FirstSheetName"].ToString();
            Sheet.SheetFormat                       = ReportList["Format_FirstSheetName"].ToString();
            Sheet.SheetPrintArea                    = ReportList["PrintArea_FirstSheet"].ToString();
            Public_Variable.SheetItems.Add(Sheet);

            Sheet.SheetNum                          = 1;
            Sheet.SheetStoredProcedure              = ReportList["SP_SecondSheetName"].ToString();
            Sheet.SheetType                         = ReportList["Type_SecondSheetName"].ToString();
            Sheet.SheetFormat                       = ReportList["Format_SecondSheetName"].ToString();
            Sheet.SheetPrintArea                    = ReportList["PrintArea_SecondSheet"].ToString();
            Public_Variable.SheetItems.Add(Sheet);

            Sheet.SheetNum                          = 2;
            Sheet.SheetStoredProcedure              = ReportList["SP_ThirdSheetName"].ToString();
            Sheet.SheetType                         = ReportList["Type_ThirdSheetName"].ToString();
            Sheet.SheetFormat                       = ReportList["Format_ThirdSheetName"].ToString();
            Sheet.SheetPrintArea                    = ReportList["PrintArea_ThirdSheet"].ToString();
            Public_Variable.SheetItems.Add(Sheet);

            Sheet.SheetNum                          = 3;
            Sheet.SheetStoredProcedure              = ReportList["SP_FourSheetName"].ToString();
            Sheet.SheetType                         = ReportList["Type_FourSheetName"].ToString();
            Sheet.SheetFormat                       = ReportList["Format_FourSheetName"].ToString();
            Sheet.SheetPrintArea                    = ReportList["PrintArea_FourSheet"].ToString();
            Public_Variable.SheetItems.Add(Sheet);

            Sheet.SheetNum                          = 4;
            Sheet.SheetStoredProcedure              = ReportList["SP_FiveSheetName"].ToString();
            Sheet.SheetType                         = ReportList["Type_FiveSheetName"].ToString();
            Sheet.SheetFormat                       = ReportList["Format_FiveSheetName"].ToString();
            Sheet.SheetFormat                       = ReportList["PrintArea_FiveSheet"].ToString();
            Public_Variable.SheetItems.Add(Sheet);

            Public_Variable.SheetItems.Reverse();
        }

        public void Run_InitStoredProcedure()
        {
            using (SqlConnection SqlConnection = new SqlConnection(Public_Variable.S_Connection))
            using (SqlDataAdapter SqlDataAdapter = new SqlDataAdapter())
            {
                SqlDataAdapter.SelectCommand = new SqlCommand(Public_Variable.S_InitSPName, SqlConnection);
                SqlDataAdapter.SelectCommand.CommandTimeout = SqlConnection.ConnectionTimeout;
                SqlDataAdapter.SelectCommand.CommandType = CommandType.StoredProcedure;
                SqlDataAdapter.SelectCommand.Parameters.Add(new SqlParameter("@START_YEAR", Public_Variable.D_Start_CurrentYear));
                SqlDataAdapter.SelectCommand.Parameters.Add(new SqlParameter("@END_YEAR", Public_Variable.D_End_CurrentYear));
                SqlDataAdapter.SelectCommand.Parameters.Add(new SqlParameter("@START_MONTH", Public_Variable.D_Start_CurrentMonth));
                SqlDataAdapter.SelectCommand.Parameters.Add(new SqlParameter("@END_MONTH", Public_Variable.D_End_CurrentMonth));
                SqlDataAdapter.SelectCommand.Parameters.Add(new SqlParameter("@START_DATE", Public_Variable.D_Start_CurrentDate));
                SqlDataAdapter.SelectCommand.Parameters.Add(new SqlParameter("@END_DATE", Public_Variable.D_End_CurrentDate));
                SqlDataAdapter.SelectCommand.Parameters.Add(new SqlParameter("@START_LASTYEAR", Public_Variable.D_Start_LastYear));
                SqlDataAdapter.SelectCommand.Parameters.Add(new SqlParameter("@END_LASTYEAR", Public_Variable.D_End_LastYear));
                SqlDataAdapter.SelectCommand.Parameters.Add(new SqlParameter("@START_MONTHLASTYEAR", Public_Variable.D_Start_MonthLastYear));
                SqlDataAdapter.SelectCommand.Parameters.Add(new SqlParameter("@END_MONTHLASTYEAR", Public_Variable.D_End_Month_LastYear));

                SqlDataAdapter.Fill(new DataSet(), "data");
            }
        }

    }
}

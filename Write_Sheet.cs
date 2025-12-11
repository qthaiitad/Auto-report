using System;
using System.Collections.Generic;
using System.Data;
using System.Data.SqlClient;

namespace Automation
{
    class Write_Sheet: Template
    {
        int row_Start = 0, row_End = 0;

        public Write_Sheet(int SheetNum)
        {
            E_Worksheet = Public_Variable.E_Package.Worksheets[SheetNum];
            E_Worksheet_Template = Public_Variable.E_Package_Template.Worksheets[SheetNum];
        }

        public void query_AutomationData(string S_SPName, string S_SheetType = null, string Filter_Code = null, string Filter_Name = null)
        {          
            using (SqlConnection SqlConnection = new SqlConnection(Public_Variable.S_Connection))
                using (SqlDataAdapter SqlDataAdapter = new SqlDataAdapter())
                {
                    SqlDataAdapter.SelectCommand = new SqlCommand(S_SPName, SqlConnection);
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

                    if (S_SheetType.Equals("SHRINK"))
                    {
                        SqlDataAdapter.SelectCommand.Parameters.Add(new SqlParameter("@FILTER_CODE", Filter_Code));
                        SqlDataAdapter.SelectCommand.Parameters.Add(new SqlParameter("@FILTER_NAME", Filter_Name));
                    }

                    SqlDataAdapter.Fill(DS_Statistics, "data");
                    DT_Statistics = DS_Statistics.Tables["data"];
                }
        }

        public void query_ManualData(string S_SPName)
        {
            using (SqlConnection SqlConnection = new SqlConnection(Public_Variable.S_Connection))
            using (SqlDataAdapter SqlDataAdapter = new SqlDataAdapter())
            {
                SqlDataAdapter.SelectCommand = new SqlCommand(S_SPName, SqlConnection);
                SqlDataAdapter.SelectCommand.CommandTimeout = SqlConnection.ConnectionTimeout;
                SqlDataAdapter.SelectCommand.CommandType = CommandType.StoredProcedure;

                foreach(Public_Variable.ST_Variable ManualItem in Public_Variable.ManualItems)
                    SqlDataAdapter.SelectCommand.Parameters.Add(new SqlParameter("@" + ManualItem.VariableName, ManualItem.VariableValue));

                SqlDataAdapter.Fill(DS_Statistics, "data");
                DT_Statistics = DS_Statistics.Tables["data"];
            }
        }

        public void write_Statistic()
        {

            row_Start = row_End = find_MinRow(find_MinRow(find_MinRow(find_MinRow(I_HeaderThree_Row, I_HeaderTwo_Row), I_HeaderOne_Row), I_Header_Row), I_Detail_Row);
            E_Worksheet.Cells.DeleteRows(row_Start, 6,true); // delete template rows
            DataRow R_Old_Single_Statistic = null;


            fill_Title();
            fill_ColumnDate();
            foreach (DataRow R_Single_Statistic in DT_Statistics.Rows)
            {
                if (is_HeaderChange(R_Old_Single_Statistic, R_Single_Statistic, HeaderItems)) //header changing
                    fill_FooterValue(R_Old_Single_Statistic, B_FooterIsActive, I_Footer_Row, FooterItems); // fill footer

                if (is_HeaderChange(R_Old_Single_Statistic, R_Single_Statistic, HeaderOneItems)) //header one changing
                    fill_FooterValue(R_Old_Single_Statistic, B_FooterOneIsActive, I_FooterOne_Row, FooterOneItems); // fill footer one

                if (is_HeaderChange(R_Old_Single_Statistic, R_Single_Statistic, HeaderTwoItems)) //header two changing
                    fill_FooterValue(R_Old_Single_Statistic, B_FooterTwoIsActive, I_FooterTwo_Row, FooterTwoItems); // fill footer two

                if (is_HeaderChange(R_Old_Single_Statistic, R_Single_Statistic, HeaderThreeItems)) //header three changing
                    fill_FooterValue(R_Old_Single_Statistic, B_FooterThreeIsActive, I_FooterThree_Row, FooterThreeItems); // fill footer three

                if (is_HeaderChange(R_Old_Single_Statistic, R_Single_Statistic, HeaderThreeItems)) //header three changing                  
                    fill_HeaderValue(R_Single_Statistic, B_HeaderThreeIsActive, I_HeaderThree_Row, HeaderThreeItems); //fill header three

                if (is_HeaderChange(R_Old_Single_Statistic, R_Single_Statistic, HeaderTwoItems)) //header two changing                  
                    fill_HeaderValue(R_Single_Statistic, B_HeaderTwoIsActive, I_HeaderTwo_Row, HeaderTwoItems); //fill header two

                if (is_HeaderChange(R_Old_Single_Statistic, R_Single_Statistic, HeaderOneItems)) //header one changing
                    fill_HeaderValue(R_Single_Statistic, B_HeaderOneIsActive, I_HeaderOne_Row, HeaderOneItems); //fill header one

                if (is_HeaderChange(R_Old_Single_Statistic, R_Single_Statistic, HeaderItems)) //header changing
                    fill_HeaderValue(R_Single_Statistic, B_HeaderIsActive, I_Header_Row, HeaderItems); //fill header

                fill_DetailValue(R_Single_Statistic, B_DetailIsActive, I_Detail_Row, DetailItems); // fill detail

                R_Old_Single_Statistic = R_Single_Statistic;
            }

            fill_FooterValue(R_Old_Single_Statistic, B_FooterIsActive, I_Footer_Row, FooterItems); // fill footer
            fill_FooterValue(R_Old_Single_Statistic, B_FooterOneIsActive, I_FooterOne_Row, FooterOneItems); // fill footer one
            fill_FooterValue(R_Old_Single_Statistic, B_FooterTwoIsActive, I_FooterTwo_Row, FooterTwoItems); // fill footer two
            fill_FooterValue(R_Old_Single_Statistic, B_FooterThreeIsActive, I_FooterThree_Row, FooterThreeItems); // fill footer three

            // fill footer function
            fill_FooterFunction(row_Start, row_End, B_FooterIsActive, B_FooterGotFunction, S_DetailText,S_FooterText, FooterItems);

            // fill footer one function
            if(B_FooterIsActive)
                fill_FooterFunction(row_Start, row_End, B_FooterOneIsActive, B_FooterOneGotFunction, S_FooterText, S_FooterOneText, FooterOneItems);
            else
                fill_FooterFunction(row_Start, row_End, B_FooterOneIsActive, B_FooterOneGotFunction, S_DetailText, S_FooterOneText, FooterOneItems);

            // fill footer two function
            fill_FooterFunction(row_Start, row_End, B_FooterTwoIsActive, B_FooterTwoGotFunction, S_FooterOneText, S_FooterTwoText, FooterTwoItems);

            // fill footer three function
            fill_FooterFunction(row_Start, row_End, B_FooterThreeIsActive, B_FooterThreeGotFunction, S_FooterTwoText, S_FooterThreeText, FooterThreeItems);


            // fill header function
            fill_HeaderFunction(row_Start, row_End, B_HeaderIsActive, B_HeaderGotFunction, S_DetailText, S_HeaderText, HeaderItems);
            // fill header one function
            if (B_HeaderIsActive)
                fill_HeaderFunction(row_Start, row_End, B_HeaderOneIsActive, B_HeaderOneGotFunction, S_HeaderText, S_HeaderOneText, HeaderOneItems);
            else
                fill_HeaderFunction(row_Start, row_End, B_HeaderOneIsActive, B_HeaderOneGotFunction, S_DetailText, S_HeaderOneText, HeaderOneItems);

            // fill header two function
            fill_HeaderFunction(row_Start, row_End, B_HeaderTwoIsActive, B_HeaderTwoGotFunction, S_HeaderOneText, S_HeaderTwoText, HeaderTwoItems);

            // fill header three function
            fill_HeaderFunction(row_Start, row_End, B_HeaderThreeIsActive, B_HeaderThreeGotFunction, S_HeaderTwoText, S_HeaderThreeText, HeaderThreeItems);

            // delete when has condition
            delete_NullHeaderFooter(S_FooterThreeText);
            delete_NullHeaderFooter(S_FooterTwoText);
            delete_NullHeaderFooter(S_FooterOneText);

            delete_NullHeaderFooter(S_HeaderThreeText);
            delete_NullHeaderFooter(S_HeaderTwoText);
            delete_NullHeaderFooter(S_HeaderOneText);

            fill_FinalSection();

            delete_Unusage(); 
        }


        public int find_MinRow(int I_row1, int I_row2)
        {
            return (I_row1 == 0 || I_row2 == 0) ? Math.Max(I_row1, I_row2) : Math.Min(I_row1, I_row2);
        }
        

        public Boolean is_HeaderChange(DataRow R_Old_Single_Statistic, DataRow R_Single_Statistic, List<Public_Variable.ST_Variable> Items)
        {
            if (R_Old_Single_Statistic == null)
                return true;

            foreach (Public_Variable.ST_Variable data in Items)
            {
               if (!data.VariableName.StartsWith("&") && (!R_Single_Statistic[data.VariableName].Equals(R_Old_Single_Statistic[data.VariableName])))
                    return true;
            }
            return false;
        }

        public void fill_Title()
        {
            if (B_TitleIsActive)
            {
                foreach (Public_Variable.ST_Variable data in TitleItems)
                {
                    string text = data.VariableName;
                    foreach (Public_Variable.ST_Variable date in Public_Variable.DateItems)
                        text = text.Replace(date.VariableName, date.VaiableNote);

                    E_Worksheet.Cells[I_Title_Row, data.Column].Value = text;
                }                
            }
        }

        public void fill_ColumnDate()
        {
            if (B_ColumnDateIsActive)
            {
                foreach (Public_Variable.ST_Variable columndate in ColumnDateItems)
                {
                    foreach (Public_Variable.ST_Variable date in Public_Variable.DateItems)
                    {
                        
                        if (!columndate.VariableName.StartsWith("&") && columndate.VariableName.Equals(date.VariableName))
                            E_Worksheet.Cells[I_ColumnDate_Row, columndate.Column].Value = date.VaiableNote;

                    }
                }              
            }
        }

        public void fill_FooterValue(DataRow R_Old_Single_Statistic, Boolean isActive, int TemplateRow, List<Public_Variable.ST_Variable> S_Data)
        {
            if (isActive)
            {
                if (R_Old_Single_Statistic != null)
                {
                    E_Worksheet.Cells.CopyRow(E_Worksheet_Template.Cells, TemplateRow, row_End);
                    foreach (Public_Variable.ST_Variable data in S_Data)
                    {
                        if (!data.VariableName.StartsWith("&"))
                        {
                            dynamic value = Convert.ChangeType(R_Old_Single_Statistic[data.VariableName], Type.GetType(R_Old_Single_Statistic[data.VariableName].GetType().ToString()));
                            E_Worksheet.Cells[row_End, data.Column].Value = value;
                        }
                    }
                    row_End++;
                }
            }
        }

        public void fill_HeaderValue(DataRow R_Single_Statistic, Boolean isActive, int TemplateRow, List<Public_Variable.ST_Variable> S_Data)
        {
            if (isActive)
            {
                E_Worksheet.Cells.CopyRow(E_Worksheet_Template.Cells, TemplateRow, row_End);
                foreach (Public_Variable.ST_Variable data in S_Data)
                {
                    if (!data.VariableName.StartsWith("&"))
                    {
                        dynamic value = Convert.ChangeType(R_Single_Statistic[data.VariableName], Type.GetType(R_Single_Statistic[data.VariableName].GetType().ToString()));
                        E_Worksheet.Cells[row_End, data.Column].Value = value;
                    }
                }
                row_End++;
            }
        }

        public void fill_DetailValue(DataRow R_Single_Statistic, Boolean isActive, int TemplateRow, List<Public_Variable.ST_Variable> S_Data)
        {
            if (isActive)
            {
                E_Worksheet.Cells.CopyRow(E_Worksheet_Template.Cells, TemplateRow, row_End);
                foreach (Public_Variable.ST_Variable data in S_Data)
                {
                    dynamic value = Convert.ChangeType(R_Single_Statistic[data.VariableName], Type.GetType(R_Single_Statistic[data.VariableName].GetType().ToString()));
                    E_Worksheet.Cells[row_End, data.Column].Value = value;
                }
                row_End++;
            }
        }

        public void fill_FooterFunction(int row_Start, int row_End, Boolean isActive, Boolean isFunction, string S_TextFind, string S_TextBind, List<Public_Variable.ST_Variable> S_Data)
        {
            if (!isActive || !isFunction)
                return;

            List<Public_Variable.ST_Variable> temporary = new List<Public_Variable.ST_Variable>(S_Data);
            for (int row = row_Start; row <= row_End; row++)
            {
                string text = E_Worksheet.Cells[row,0].Value == null ? string.Empty : E_Worksheet.Cells[row,0].Value.ToString();

                if (text.Equals(S_TextFind))
                    for (int index = 0; index < S_Data.Count; index++)
                        if (S_Data[index].VariableName.StartsWith("&"))
                        {
                            Public_Variable.ST_Variable newone = temporary[index];

                            dynamic value = 0;
                            if (!(E_Worksheet.Cells[row, newone.Column].Value == null
                                            || E_Worksheet.Cells[row, newone.Column].Value.ToString() == String.Empty))
                                value = E_Worksheet.Cells[row, newone.Column].Value;

                            if (newone.VariableValue == null)
                                newone.VariableValue = 0;

                            newone.VariableValue = newone.VariableValue + value;

                            newone.VariableCount++;
                            temporary[index] = newone;
                        }

                if (text.Equals(S_TextBind))
                {
                    foreach (Public_Variable.ST_Variable data in temporary)
                    {
                        if (data.VariableName.Equals("&sum"))
                            E_Worksheet.Cells[row, data.Column].Value = data.VariableValue;
                        else if (data.VariableName.Equals("&avg"))
                        {
                            if (data.VariableCount == 0)
                                E_Worksheet.Cells[row, data.Column].Value = null;
                            else
                                E_Worksheet.Cells[row, data.Column].Value = data.VariableValue / data.VariableCount;
                        }
                    }

                    temporary = new List<Public_Variable.ST_Variable>(S_Data);
                }
            }
        }


        public void fill_HeaderFunction(int row_Start, int row_End, Boolean isActive, Boolean isFunction, string S_TextFind, string S_TextBind, List<Public_Variable.ST_Variable> S_Data)
        {
            if (!isActive || !isFunction)
                return;

            List<Public_Variable.ST_Variable> temporary = new List<Public_Variable.ST_Variable>(S_Data);
            for (int row = row_End; row >= row_Start; row--)
            {
                string text = E_Worksheet.Cells[row,0].Value == null ? string.Empty : E_Worksheet.Cells[row,0].Value.ToString();
                if (text.Equals(S_TextFind))
                {
                    for (int index = 0; index < S_Data.Count; index++)
                    {
                        if (S_Data[index].VariableName.StartsWith("&"))
                        {
                            Public_Variable.ST_Variable newone = temporary[index];

                            dynamic value = 0;
                            if (!(E_Worksheet.Cells[row, newone.Column].Value == null || E_Worksheet.Cells[row, newone.Column].Value.ToString() == String.Empty))
                                value = E_Worksheet.Cells[row, newone.Column].Value;

                            if (newone.VariableValue == null)
                                newone.VariableValue = 0;

                            newone.VariableValue = newone.VariableValue + value;

                            newone.VariableCount++;
                            temporary[index] = newone;
                        }
                    }
                }

                if (text.Equals(S_TextBind))
                {
                    foreach (Public_Variable.ST_Variable data in temporary)
                    {
                        if (data.VariableName.Equals("&sum"))
                            E_Worksheet.Cells[row, data.Column].Value = data.VariableValue;
                        else if (data.VariableName.Equals("&avg"))
                        {
                            if (data.VariableCount == 0)
                                E_Worksheet.Cells[row, data.Column].Value = null;
                            else
                                E_Worksheet.Cells[row, data.Column].Value = data.VariableValue / data.VariableCount;
                        }
                    }
                    temporary = new List<Public_Variable.ST_Variable>(S_Data);
                }
            }
        }


        public void delete_NullHeaderFooter(string S_TextFind)
        {
            for (int row = row_End; row >= row_Start; row--)
            {
                string text = E_Worksheet.Cells[row, 0].Value == null ? string.Empty : E_Worksheet.Cells[row, 0].Value.ToString();
                if (text.Equals(S_TextFind))
                {
                    string active = E_Worksheet.Cells[row, 1].Value.ToString();
                    if(active.StartsWith("2-"))
                    {
                        string cell_Compare = active.Replace("2-","") + (row + 1) ;
                        if(E_Worksheet.Cells[cell_Compare].Value == null || E_Worksheet.Cells[cell_Compare].Value.ToString() == String.Empty)
                        {
                            E_Worksheet.Cells.DeleteRow(row);
                            row_End--;
                        }

                    }
                }
            }
        }

        public void fill_FinalSection()
        {
            E_Worksheet.Cells.CopyRows(E_Worksheet_Template.Cells, I_FinalStart_Row, row_End, I_FinalEnd_Row - I_FinalStart_Row + 1);
        }

        public void delete_Unusage()
        {
            if (B_ColumnDateIsActive == false && I_ColumnDate_Row != 0)
                E_Worksheet.Cells.DeleteRow(I_ColumnDate_Row);

            if (B_TitleIsActive == false && I_Title_Row != 0)
                E_Worksheet.Cells.DeleteRow(I_Title_Row);

            E_Worksheet.Cells.DeleteColumns(0, 2, true);
        }

    }
}

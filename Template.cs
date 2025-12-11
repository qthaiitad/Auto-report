using System;
using System.Collections.Generic;
using System.Windows.Forms;

namespace Automation
{
    class Template: Unit
    {
        public void read_Template()
        {
            read_TemplateVariable(S_TitleText, ref I_Title_Row, ref B_TitleIsActive, ref B_TitleGotFunction, ref TitleItems);
            read_TemplateVariable(S_ColumnDateText, ref I_ColumnDate_Row, ref B_ColumnDateIsActive, ref B_ColumnDateGotFunction, ref ColumnDateItems);
            read_TemplateVariable(S_DetailText, ref I_Detail_Row, ref B_DetailIsActive, ref B_DetailGotFunction, ref DetailItems);
            read_TemplateVariable(S_HeaderText, ref I_Header_Row, ref B_HeaderIsActive, ref B_HeaderGotFunction, ref HeaderItems);
            read_TemplateVariable(S_FooterText, ref I_Footer_Row, ref B_FooterIsActive, ref B_FooterGotFunction, ref FooterItems);
            read_TemplateVariable(S_HeaderOneText, ref I_HeaderOne_Row, ref B_HeaderOneIsActive, ref B_HeaderOneGotFunction, ref HeaderOneItems);
            read_TemplateVariable(S_FooterOneText, ref I_FooterOne_Row, ref B_FooterOneIsActive, ref B_FooterOneGotFunction, ref FooterOneItems);
            read_TemplateVariable(S_HeaderTwoText, ref I_HeaderTwo_Row, ref B_HeaderTwoIsActive, ref B_HeaderTwoGotFunction, ref HeaderTwoItems);
            read_TemplateVariable(S_FooterTwoText, ref I_FooterTwo_Row, ref B_FooterTwoIsActive, ref B_FooterTwoGotFunction, ref FooterTwoItems);
            read_TemplateVariable(S_HeaderThreeText, ref I_HeaderThree_Row, ref B_HeaderThreeIsActive, ref B_HeaderThreeGotFunction, ref HeaderThreeItems);
            read_TemplateVariable(S_FooterThreeText, ref I_FooterThree_Row, ref B_FooterThreeIsActive, ref B_FooterThreeGotFunction, ref FooterThreeItems);

            read_TemplateVariable(S_FinalStartText, ref I_FinalStart_Row, ref B_FinalStartIsActive, ref B_FinalStartGotFunction, ref FinalStartItems);
            read_TemplateVariable(S_FinalEndText, ref I_FinalEnd_Row, ref B_FinalEndIsActive, ref B_FinalEndGotFunction, ref FinalEndItems);
            read_Template_Rows();
        }


        public void read_TemplateVariable(string S_TextFind, ref int I_RowPosition, ref Boolean B_IsActive, ref Boolean B_Gotfunction, ref List<Public_Variable.ST_Variable> S_Data)
        {
            for (int row = I_RowColStart; row <= I_RowColEnd; row++)
            {
                string text = E_Worksheet_Template.Cells[row,0].Value == null ? string.Empty : E_Worksheet_Template.Cells[row, 0].Value.ToString();
                if (text.Equals(S_TextFind))
                {
                    I_RowPosition = row;

                    string active = E_Worksheet_Template.Cells[row,1].Value == null ? string.Empty : E_Worksheet_Template.Cells[row, 1].Value.ToString();
                    if (!active.Equals("0"))
                        B_IsActive = true;

                    for (int column = I_ColumnStart; column <= I_RowColEnd; column++) // limit 200 columns
                    {
                        string name = E_Worksheet_Template.Cells[row, column].Value == null ? string.Empty : E_Worksheet_Template.Cells[row, column].Value.ToString();
                        if (name.StartsWith("$") || name.StartsWith("&"))
                        {
                            Public_Variable.ST_Variable data = new Public_Variable.ST_Variable();
                            data.VariableName = name.StartsWith("$") ? name.Remove(0, 1) : name;
                            B_Gotfunction = name.StartsWith("&") ? true : false;
                            data.Column = column;
                            data.Row = I_RowPosition;
                            S_Data.Add(data);
                        }
                    }
                    return;
                }
            }
        }

        public void read_Template_Rows()
        {
            if (B_DetailIsActive)
                E_DetailRow = E_Worksheet_Template.Cells.CreateRange(I_Detail_Row, I_RowColStart, 1, I_RowColEnd);
            if (B_HeaderIsActive)
                E_HeaderRow = E_Worksheet_Template.Cells.CreateRange(I_Header_Row, I_RowColStart, 1, I_RowColEnd);
            if (B_FooterIsActive)
                E_FooterRow = E_Worksheet_Template.Cells.CreateRange(I_Footer_Row, I_RowColStart, 1, I_RowColEnd);
            if (B_HeaderOneIsActive)
                E_HeaderOneRow = E_Worksheet_Template.Cells.CreateRange(I_HeaderOne_Row, I_RowColStart, 1, I_RowColEnd);
            if (B_FooterOneIsActive)
                E_FooterOneRow = E_Worksheet_Template.Cells.CreateRange(I_FooterOne_Row, I_RowColStart, 1, I_RowColEnd);

            if (B_FinalStartIsActive)
                E_FinalRow = E_Worksheet_Template.Cells.CreateRange(I_FinalStart_Row, I_RowColStart, I_FinalEnd_Row - I_FinalStart_Row + 1, I_RowColEnd);
        }
    }
}

using Aspose.Cells;
using System;
using System.Collections.Generic;
using System.Data;

namespace Automation
{
    class Unit
    {
        public const int        I_RowColStart = 0, I_ColumnStart = 2;
        public int              I_RowColEnd = Public_Variable.I_Template_RowColEnd;
        public const string S_TitleText = "Title", S_ColumnDateText = "Column Date",
                                S_DetailText = "Detail", S_HeaderText = "Group Header", S_FooterText = "Group Footer",
                                S_HeaderOneText = "Group Header 1", S_FooterOneText = "Group Footer 1",
                                S_HeaderTwoText = "Group Header 2", S_FooterTwoText = "Group Footer 2",
                                S_HeaderThreeText = "Group Header 3", S_FooterThreeText = "Group Footer 3",
                                S_FinalStartText = "FinalStart", S_FinalEndText = "FinalEnd";



        public int              I_Title_Row = 0, I_ColumnDate_Row = 0,
                                I_Detail_Row = 0,
                                I_Header_Row = 0, I_Footer_Row = 0,
                                I_HeaderOne_Row = 0, I_FooterOne_Row = 0,
                                I_HeaderTwo_Row = 0, I_FooterTwo_Row = 0,
                                I_HeaderThree_Row = 0, I_FooterThree_Row = 0,
                                I_FinalStart_Row = 0, I_FinalEnd_Row = 0;


        public Boolean B_TitleIsActive = false, B_ColumnDateIsActive = false,
                                B_DetailIsActive = true, B_HeaderIsActive = false, B_FooterIsActive = false,
                                B_HeaderOneIsActive = false, B_FooterOneIsActive = false,
                                B_HeaderTwoIsActive = false, B_FooterTwoIsActive = false,
                                B_HeaderThreeIsActive = false, B_FooterThreeIsActive = false,
                                B_FinalStartIsActive = false, B_FinalEndIsActive = false,

                                B_TitleGotFunction = false, B_ColumnDateGotFunction = false,
                                B_DetailGotFunction = false, B_HeaderGotFunction = false, B_FooterGotFunction = false,
                                B_HeaderOneGotFunction = false, B_FooterOneGotFunction = false,
                                B_HeaderTwoGotFunction = false, B_FooterTwoGotFunction = false,
                                B_HeaderThreeGotFunction = false, B_FooterThreeGotFunction = false,
                                B_FinalStartGotFunction = false, B_FinalEndGotFunction = false;


        public List<Public_Variable.ST_Variable> TitleItems         = new List<Public_Variable.ST_Variable>();
        public List<Public_Variable.ST_Variable> ColumnDateItems    = new List<Public_Variable.ST_Variable>();
        public List<Public_Variable.ST_Variable> DetailItems        = new List<Public_Variable.ST_Variable>();
        public List<Public_Variable.ST_Variable> HeaderItems        = new List<Public_Variable.ST_Variable>();
        public List<Public_Variable.ST_Variable> FooterItems        = new List<Public_Variable.ST_Variable>();
        public List<Public_Variable.ST_Variable> HeaderOneItems     = new List<Public_Variable.ST_Variable>();
        public List<Public_Variable.ST_Variable> FooterOneItems     = new List<Public_Variable.ST_Variable>();
        public List<Public_Variable.ST_Variable> HeaderTwoItems     = new List<Public_Variable.ST_Variable>();
        public List<Public_Variable.ST_Variable> FooterTwoItems     = new List<Public_Variable.ST_Variable>();
        public List<Public_Variable.ST_Variable> HeaderThreeItems   = new List<Public_Variable.ST_Variable>();
        public List<Public_Variable.ST_Variable> FooterThreeItems   = new List<Public_Variable.ST_Variable>();
        public List<Public_Variable.ST_Variable> FinalStartItems    = new List<Public_Variable.ST_Variable>();
        public List<Public_Variable.ST_Variable> FinalEndItems      = new List<Public_Variable.ST_Variable>();

        public DataSet      DS_Statistics = new DataSet();
        public DataTable    DT_Statistics = new DataTable();

        public Worksheet    E_Worksheet = null, E_Worksheet_Template = null;
        public Range E_DetailRow = null, E_HeaderRow = null, E_FooterRow = null, E_HeaderOneRow = null, E_FooterOneRow = null, E_FinalRow = null;
    }
}

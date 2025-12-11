using System.Data;
using System.Windows.Forms;
using System.Data.SqlClient;
using System.Collections.Generic;
using System;

namespace Automation
{
    public partial class Manual_Form : Form
    {
        private const string    S_SPName = "Z_MANUAL_REPORTLIST";

        public Manual_Form()
        {
            InitializeComponent();
            Init_Manual.Init_Date();
            Init_Manual.Init_ColumnDate();

            Init_TreeView();
        }

        private void Init_TreeView()
        {
            using (SqlConnection SqlConnection      = new SqlConnection(Public_Variable.S_Connection))
            using (SqlDataAdapter SqlDataAdapter    = new SqlDataAdapter())
            {
                SqlDataAdapter.SelectCommand                = new SqlCommand(S_SPName, SqlConnection);
                SqlDataAdapter.SelectCommand.CommandType    = CommandType.StoredProcedure;
                SqlDataAdapter.SelectCommand.Parameters.Add(new SqlParameter("@ACTION", "GET_REPORTLIST"));
                SqlDataAdapter.SelectCommand.Parameters.Add(new SqlParameter("@PCNAME", System.Environment.MachineName));

                DataSet DS_ReportList               = new DataSet();
                DataTable DT_ReportList = new DataTable();
                SqlDataAdapter.Fill(DS_ReportList, "data");
                DT_ReportList                       = DS_ReportList.Tables["data"];

                foreach (DataRow DR_ReportList in DT_ReportList.Rows)
                    treeView1.Nodes.Add(DR_ReportList["Id"].ToString(), DR_ReportList["Report_Name"].ToString());
            }
        }



        private void Destroy_ReportLayout()
        {
            Public_Variable.RadioGroupItems = new List<Public_Variable.ST_LayoutItem>();
            splitContainer1.Panel2.Controls.Clear();
        }

        private void Build_ReportLayout(DataSet DS_ItemList)
        {
            DataTable   DT_ItemList         = new DataTable();
            DT_ItemList                     = DS_ItemList.Tables["data"];
            int YPosition                   = 30;            

            foreach (DataRow DR_ItemList in DT_ItemList.Rows)
            {
                if (!DR_ItemList["Item_Type"].Equals("RadioButton"))
                {
                    Label Label = new Label();
                    Label.Location = new System.Drawing.Point(50, YPosition);
                    Label.Name = "Label_" + DR_ItemList["Item_Name"];
                    Label.Text = DR_ItemList["Label"].ToString();
                    Label.TextAlign = System.Drawing.ContentAlignment.MiddleLeft;
                    Label.Parent = splitContainer1.Panel2;
                }

                if (DR_ItemList["Item_Type"].Equals("ComboBox"))
                {
                    ComboBox ComboBox = new ComboBox();
                    ComboBox.Location = new System.Drawing.Point(200, YPosition);
                    ComboBox.Size = new System.Drawing.Size(200, 150);
                    ComboBox.Name = DR_ItemList["Item_Name"].ToString();
                    ComboBox.Parent = splitContainer1.Panel2;
                    ComboBox.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDown;
                    ComboBox.AutoCompleteMode = AutoCompleteMode.SuggestAppend;
                    ComboBox.AutoCompleteSource = AutoCompleteSource.ListItems;

                    using (SqlConnection SqlConnection = new SqlConnection(Public_Variable.S_Connection))
                    using (SqlDataAdapter SqlDataAdapter = new SqlDataAdapter())
                    {
                        SqlDataAdapter.SelectCommand = new SqlCommand("Z_COMMON_COMBOBOX", SqlConnection);
                        SqlDataAdapter.SelectCommand.CommandType = CommandType.StoredProcedure;
                        SqlDataAdapter.SelectCommand.Parameters.Add(new SqlParameter("@ACTION", DR_ItemList["Data_Source"]));

                        DataSet DS_ComboBox = new DataSet();
                        SqlDataAdapter.Fill(DS_ComboBox, "data");
                        ComboBox.DataSource = DS_ComboBox.Tables["data"];
                        ComboBox.DisplayMember = "Display";
                        ComboBox.ValueMember = "Value";
                        //ComboBox.SelectedValue = DR_ItemList["Default_Value"].ToString();                        
                    }

                    // RELOAD VALUE AFTER CHOOSE
                    if(!string.IsNullOrEmpty(DR_ItemList["Effect_Below"].ToString()))   
                        ComboBox.SelectedIndexChanged += new System.EventHandler(Combobox_SelectedValueChanged);
                }
                else if (DR_ItemList["Item_Type"].Equals("DateTime"))
                {
                    DateTimePicker DateTimePicker = new DateTimePicker();
                    DateTimePicker.Location = new System.Drawing.Point(200, YPosition);
                    DateTimePicker.Size = new System.Drawing.Size(200, 150);
                    DateTimePicker.Name = DR_ItemList["Item_Name"].ToString();
                    DateTimePicker.Parent = splitContainer1.Panel2;
                    //DateTimePicker.CustomFormat = "MMMM dd, yyyy - dddd";

                    if (DR_ItemList["Default_Value"].Equals("START_MONTH"))
                        DateTimePicker.Value = Public_Variable.D_Start_CurrentMonth;
                    else if (DR_ItemList["Default_Value"].Equals("END_MONTH"))
                        DateTimePicker.Value = Public_Variable.D_End_CurrentMonth;
                    else if (DR_ItemList["Default_Value"].Equals("START_YEAR"))
                        DateTimePicker.Value = Public_Variable.D_Start_CurrentYear;
                    else if (DR_ItemList["Default_Value"].Equals("END_YEAR"))
                        DateTimePicker.Value = Public_Variable.D_End_CurrentYear;
                }
                else if (DR_ItemList["Item_Type"].Equals("TextBox"))
                {
                    TextBox TextBox = new TextBox();
                    TextBox.Location = new System.Drawing.Point(200, YPosition);
                    TextBox.Size = new System.Drawing.Size(200, 150);
                    TextBox.Name = DR_ItemList["Item_Name"].ToString();
                    TextBox.Text = DR_ItemList["Default_Value"].ToString();
                    TextBox.Parent = splitContainer1.Panel2;
                }
                else if (DR_ItemList["Item_Type"].Equals("CheckBox"))
                {
                    CheckBox CheckBox = new CheckBox();
                    CheckBox.Location = new System.Drawing.Point(200, YPosition);
                    CheckBox.Name = DR_ItemList["Item_Name"].ToString();
                    CheckBox.Text = DR_ItemList["Item_Text"].ToString();
                    if (!string.IsNullOrEmpty(DR_ItemList["Default_Value"].ToString()))
                        CheckBox.Checked = true;
                    CheckBox.Parent = splitContainer1.Panel2;
                }
                else if (DR_ItemList["Item_Type"].Equals("RadioButton"))
                    if (!Build_RadioButtonGroup(int.Parse(treeView1.SelectedNode.Name), DR_ItemList["Label"].ToString(), DR_ItemList["Item_Name"].ToString(), DR_ItemList["GroupBoxControl"].ToString(), 200, YPosition))
                        continue;
                

                YPosition = YPosition + 40;
            }

            // LOAD DEFAULT VALUE
            Combobox_DefaultValue(int.Parse(treeView1.SelectedNode.Name));

            Button Button               = new Button();
            Button.Location             = new System.Drawing.Point(50, YPosition);
            Button.Size                 = new System.Drawing.Size(150, 30);
            Button.Name                 = "Submit";
            Button.Text                 = "Generate Report";
            Button.BackColor            = System.Drawing.Color.Bisque;
            Button.Parent               = splitContainer1.Panel2;
            Button.Click                += new System.EventHandler(Generate_Report);

        }

        private void Combobox_DefaultValue(int I_Report_Id)
        {
            using (SqlConnection SqlConnection = new SqlConnection(Public_Variable.S_Connection))
            using (SqlDataAdapter SqlDataAdapter = new SqlDataAdapter())
            {
                SqlDataAdapter.SelectCommand = new SqlCommand(S_SPName, SqlConnection);
                SqlDataAdapter.SelectCommand.CommandType = CommandType.StoredProcedure;
                SqlDataAdapter.SelectCommand.Parameters.Add(new SqlParameter("@ACTION", "GET_REPORTCOMBOBOX"));
                SqlDataAdapter.SelectCommand.Parameters.Add(new SqlParameter("@REPORT_ID", I_Report_Id));

                DataSet DS_ComboBox = new DataSet();
                SqlDataAdapter.Fill(DS_ComboBox, "data");
                DataTable DT_ComboBox = new DataTable();
                DT_ComboBox = DS_ComboBox.Tables["data"];

                foreach (DataRow DR_ComboBox in DT_ComboBox.Rows)
                    ((ComboBox)splitContainer1.Panel2.Controls[DR_ComboBox["Item_Name"].ToString()]).SelectedValue = DR_ComboBox["Default_Value"].ToString();
            }
        }

        private void Combobox_SelectedValueChanged(object sender, EventArgs e)
        {
            if (((ComboBox)sender).SelectedValue == null)
                return;

            DataSet DS_ComboBox = new DataSet();
            DataTable DT_ComboBox = new DataTable();
            using (SqlConnection SqlConnection = new SqlConnection(Public_Variable.S_Connection))
            using (SqlDataAdapter SqlDataAdapter = new SqlDataAdapter())
            {
                SqlDataAdapter.SelectCommand = new SqlCommand(S_SPName, SqlConnection);
                SqlDataAdapter.SelectCommand.CommandType = CommandType.StoredProcedure;
                SqlDataAdapter.SelectCommand.Parameters.Add(new SqlParameter("@ACTION", "GET_REPORTEFFECTITEMS"));
                SqlDataAdapter.SelectCommand.Parameters.Add(new SqlParameter("@REPORT_ID", treeView1.SelectedNode.Name));
                SqlDataAdapter.SelectCommand.Parameters.Add(new SqlParameter("@ITEMNAME", ((ComboBox)sender).Name));
                SqlDataAdapter.Fill(DS_ComboBox, "data");
                DT_ComboBox = DS_ComboBox.Tables["data"];
            }

            foreach (DataRow DR_ComboBox in DT_ComboBox.Rows)
            {
                using (SqlConnection SqlConnection = new SqlConnection(Public_Variable.S_Connection))
                using (SqlDataAdapter SqlDataAdapter = new SqlDataAdapter())
                {
                    SqlDataAdapter.SelectCommand = new SqlCommand("Z_COMMON_COMBOBOX", SqlConnection);
                    SqlDataAdapter.SelectCommand.CommandType = CommandType.StoredProcedure;
                    SqlDataAdapter.SelectCommand.Parameters.Add(new SqlParameter("@ACTION", DR_ComboBox["Data_Source"]));
                    SqlDataAdapter.SelectCommand.Parameters.Add(new SqlParameter("@FILTERVALUE", ((ComboBox)sender).SelectedValue.ToString()));

                    DataSet DS_DataSource = new DataSet();
                    SqlDataAdapter.Fill(DS_DataSource, "data");
                    ((ComboBox)splitContainer1.Panel2.Controls[DR_ComboBox["Item_Name"].ToString()]).DataSource = DS_DataSource.Tables["data"];
                }               
            }
        }

        private bool Build_RadioButtonGroup(int I_Report_Id, string S_Label, string S_RadioName, string S_GroupBoxControl, int I_XPosition, int I_YPostition)
        {
            // CHECK RADIO WAS BUILT OR NOT
            foreach(Public_Variable.ST_LayoutItem RadioGroupItem in Public_Variable.RadioGroupItems)
                if (RadioGroupItem.ItemName.Equals(S_RadioName) && RadioGroupItem.GroupBoxControl.Equals(S_GroupBoxControl))
                    return false;

            Public_Variable.RadioGroupItems = new List<Public_Variable.ST_LayoutItem>();
            using (SqlConnection SqlConnection = new SqlConnection(Public_Variable.S_Connection))
            using (SqlDataAdapter SqlDataAdapter = new SqlDataAdapter())
            {
                SqlDataAdapter.SelectCommand = new SqlCommand(S_SPName, SqlConnection);
                SqlDataAdapter.SelectCommand.CommandType = CommandType.StoredProcedure;
                SqlDataAdapter.SelectCommand.Parameters.Add(new SqlParameter("@ACTION", "GET_REPORTGROUPBOX"));
                SqlDataAdapter.SelectCommand.Parameters.Add(new SqlParameter("@REPORT_ID", I_Report_Id));
                SqlDataAdapter.SelectCommand.Parameters.Add(new SqlParameter("@GROUPBOXCONTROL", S_GroupBoxControl));

                DataSet DS_GroupBox = new DataSet();
                SqlDataAdapter.Fill(DS_GroupBox, "data");
                DataTable DT_GroupBox = new DataTable();
                DT_GroupBox = DS_GroupBox.Tables["data"];

                foreach (DataRow DR_GroupBox in DT_GroupBox.Rows)
                {
                    Public_Variable.ST_LayoutItem data  = new Public_Variable.ST_LayoutItem();
                    data.ItemName                       = DR_GroupBox["Item_Name"].ToString();
                    data.ItemText                       = DR_GroupBox["Item_Text"].ToString();
                    data.GroupBoxControl                = DR_GroupBox["GroupBoxControl"].ToString();
                    data.ItemDefaultValue               = DR_GroupBox["Default_Value"].ToString();
                    Public_Variable.RadioGroupItems.Add(data);
                }
            }

            Label Label = new Label();
            Label.Location = new System.Drawing.Point(50, I_YPostition);
            Label.Text = S_Label;
            Label.TextAlign = System.Drawing.ContentAlignment.MiddleLeft;
            Label.Parent = splitContainer1.Panel2;

            GroupBox GroupBox = new GroupBox();
            GroupBox.Paint += delegate (object o, PaintEventArgs p) // hook
            {
                p.Graphics.Clear(System.Drawing.SystemColors.Info);
            };
            GroupBox.Location = new System.Drawing.Point(I_XPosition, I_YPostition);
            
            GroupBox.Name = S_GroupBoxControl;

            int I_RadioButtonXPosition = 0;
            foreach (Public_Variable.ST_LayoutItem RadioGroupItem in Public_Variable.RadioGroupItems)
            {
                RadioButton RadioButton = new RadioButton();
                RadioButton.Location = new System.Drawing.Point(I_RadioButtonXPosition, 0);
                RadioButton.Name = RadioGroupItem.ItemName;
                RadioButton.Text = RadioGroupItem.ItemText;
                if (!string.IsNullOrEmpty(RadioGroupItem.ItemDefaultValue))
                    RadioButton.Checked = true;
                RadioButton.Parent = GroupBox;

                I_RadioButtonXPosition = I_RadioButtonXPosition + 120;
            }

            GroupBox.Size = new System.Drawing.Size(I_RadioButtonXPosition + 320, 30);
            GroupBox.Parent = splitContainer1.Panel2;

            return true;
        }

        private void Generate_Report(object sender, System.EventArgs e)
        {
            using (SqlConnection    SqlConnection           = new SqlConnection(Public_Variable.S_Connection))
            using (SqlDataAdapter   SqlDataAdapter          = new SqlDataAdapter())
            {
                SqlDataAdapter.SelectCommand = new SqlCommand(S_SPName, SqlConnection);
                SqlDataAdapter.SelectCommand.CommandType    = CommandType.StoredProcedure;
                SqlDataAdapter.SelectCommand.Parameters.Add(new SqlParameter("@ACTION", "GET_REPORTLAYOUT"));
                SqlDataAdapter.SelectCommand.Parameters.Add(new SqlParameter("@REPORT_ID", treeView1.SelectedNode.Name));

                DataSet     DS_ItemList = new DataSet();
                DataTable   DT_ItemList = new DataTable();
                SqlDataAdapter.Fill(DS_ItemList, "data");
                DT_ItemList = DS_ItemList.Tables["data"];

                Public_Variable.ManualItems = new List<Public_Variable.ST_Variable>();
                foreach (DataRow DR_ItemList in DT_ItemList.Rows)
                {
                    Public_Variable.ST_Variable data    = new Public_Variable.ST_Variable();
                    data.VariableName                   = DR_ItemList["Item_Name"].ToString();

                    if (DR_ItemList["Item_Type"].Equals("ComboBox"))
                        data.VariableValue = ((ComboBox)splitContainer1.Panel2.Controls[DR_ItemList["Item_Name"].ToString()]).SelectedValue;
                    else if (DR_ItemList["Item_Type"].Equals("DateTime"))
                        data.VariableValue = ((DateTimePicker)splitContainer1.Panel2.Controls[DR_ItemList["Item_Name"].ToString()]).Value.ToString("M/d/yyyy");
                    else if (DR_ItemList["Item_Type"].Equals("TextBox"))
                        data.VariableValue = splitContainer1.Panel2.Controls[DR_ItemList["Item_Name"].ToString()].Text;

                    Public_Variable.ManualItems.Add(data);
                }
            }

            Manual_Routing Manual_Routing = new Manual_Routing();
            Manual_Routing.Route(treeView1.SelectedNode.Name);
        }

        private void treeView1_AfterSelect(object sender, TreeViewEventArgs e)
        {
            using (SqlConnection SqlConnection = new SqlConnection(Public_Variable.S_Connection))
            using (SqlDataAdapter SqlDataAdapter = new SqlDataAdapter())
            {
                SqlDataAdapter.SelectCommand = new SqlCommand(S_SPName, SqlConnection);
                SqlDataAdapter.SelectCommand.CommandType = CommandType.StoredProcedure;
                SqlDataAdapter.SelectCommand.Parameters.Add(new SqlParameter("@ACTION", "GET_REPORTLAYOUT"));
                SqlDataAdapter.SelectCommand.Parameters.Add(new SqlParameter("@REPORT_ID", treeView1.SelectedNode.Name));

                DataSet DS_ItemList = new DataSet();
                SqlDataAdapter.Fill(DS_ItemList, "data");
                Destroy_ReportLayout();
                Build_ReportLayout(DS_ItemList);
            }
        }
    }
}

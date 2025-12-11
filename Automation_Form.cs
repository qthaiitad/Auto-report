using System.Windows.Forms;
using System.Data.SqlClient;
using System.Data;

namespace Automation
{
    public partial class Application : Form
    {
        private const string S_SPName = "Z_AUTO_REPORTLIST";
        private DataSet DS_ReportList = new DataSet();
        private DataTable DT_ReportList = new DataTable();

        public Application()
        {
            InitializeComponent();

            using (SqlConnection SqlConnection = new SqlConnection(Public_Variable.S_Connection))
                using (SqlDataAdapter SqlDataAdapter = new SqlDataAdapter())
                {
                    SqlDataAdapter.SelectCommand = new SqlCommand(S_SPName, SqlConnection);
                    SqlDataAdapter.SelectCommand.CommandType = CommandType.StoredProcedure;
                    SqlDataAdapter.Fill(DS_ReportList, "data");
                    DT_ReportList = DS_ReportList.Tables["data"];
                    dataGridView1.DataSource = DT_ReportList;
                    dataGridView1.Columns["id"].Width = 50;
                    dataGridView1.Columns["Report_Name"].Width = 200;
                    dataGridView1.Columns["SP_FirstSheetName"].Width = 200;
            }
        }

        private void dataGridView1_CellFormatting(object sender, DataGridViewCellFormattingEventArgs e)
        {
            dataGridView1.Rows[e.RowIndex].Cells[0].Value = "Test";
            dataGridView1.Rows[e.RowIndex].Cells[1].Value = "Run";
        }

        private void dataGridView1_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            string column = dataGridView1.Columns[e.ColumnIndex].Name;
            if (column == "Test")
            {
                Automation_Routing Automation_Routing = new Automation_Routing();
                Automation_Routing.Route(dataGridView1.Rows[e.RowIndex].Cells["Id"].Value.ToString(), false, true);
            }
            else if (column == "Run")
            {
                Automation_Routing Automation_Routing = new Automation_Routing();
                Automation_Routing.Route(dataGridView1.Rows[e.RowIndex].Cells["Id"].Value.ToString(), true, true);
            }

        }
    }
}

using System;
using System.Data;
using System.IO;
using System.Linq;
using System.Windows.Forms;

namespace Automation
{
    class Notepad
    {       
        public void write_LogError(Exception Ex)
        {
            if (Public_Variable.S_LogFile_Path == null)
                Public_Variable.S_LogFile_Path = @"C:\\PDEmail\\General_Log.txt";
            using (StreamWriter writer = new StreamWriter(Public_Variable.S_LogFile_Path, true))
            {
                writer.WriteLine("Message :" + Ex.Message + "<br/>" + Environment.NewLine + "StackTrace :" + Ex.StackTrace + "" + Environment.NewLine + "Date :" + DateTime.Now.ToString());
                writer.WriteLine(Ex.ToString());
                writer.WriteLine(Environment.NewLine + "-----------------------------------------------------------------------------" + Environment.NewLine);
            }
        }

        public void write_LogNormal(String Content)
        {
            if (Public_Variable.S_LogFile_Path == null)
                Public_Variable.S_LogFile_Path = @"C:\\PDEmail\\General_Log.txt";
            using (StreamWriter writer = new StreamWriter(Public_Variable.S_LogFile_Path, true))
            {
                writer.WriteLine("Date :" + DateTime.Now.ToString());
                writer.WriteLine(Content);
                writer.WriteLine(Environment.NewLine + "-----------------------------------------------------------------------------" + Environment.NewLine);
            }
        }
    }
}

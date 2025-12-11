using System;
using System.Windows.Forms;

namespace Automation
{
    static class Main_Program
    {
        [STAThread]
        static void Main(string[] args)
        {
        
                try
                {
                    // UI Mode
                    System.Windows.Forms.Application.EnableVisualStyles();
                    System.Windows.Forms.Application.SetCompatibleTextRenderingDefault(false);
                    System.Windows.Forms.Application.Run(new Application());
                    
                }
                catch (Exception Ex)
                {
                    Notepad Notepad = new Notepad();
                    Notepad.write_LogError(Ex);
                    MessageBox.Show("Fail! Please review log file");
                }           

        }
    }
        

}

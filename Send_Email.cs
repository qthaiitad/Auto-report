using System.Net.Mail;
using System.Data;

namespace Automation
{
    class Send_Email
    {        
        SmtpClient SmtpClient = new SmtpClient("webmail.gic.com.vn");

        public void Send_SingleReport()
        {
            MailMessage MailMessage = new MailMessage();
            MailMessage.From = new MailAddress("MRSSupport@gic.com.vn");
            foreach (string To_Recipient in Public_Variable.S_EmailTo)
                MailMessage.To.Add(To_Recipient);
            foreach (string Bcc_Recipient in Public_Variable.S_EmailBCC)
                MailMessage.Bcc.Add(Bcc_Recipient);

            //SmtpClient.EnableSsl        = true;
            //SmtpClient.Port             = 587;       // 587 or 25
            //SmtpClient.Timeout          = 50000; // default 100000
            SmtpClient.Credentials      = new System.Net.NetworkCredential("MRSSupport", "MRSSupport@123gic");
            MailMessage.IsBodyHtml      = true;
            MailMessage.Subject         = Public_Variable.S_ReportName + "  " + Public_Variable.D_Start_CurrentDate.Day + "/" + Public_Variable.D_Start_CurrentDate.Month + "/" + Public_Variable.D_Start_CurrentDate.Year;
            Attachment Attachment       = new Attachment(Public_Variable.S_Extract_Path);
            Attachment.Name             = Public_Variable.D_Start_CurrentDate.Year + Public_Variable.D_Start_CurrentDate.ToString("MM") + Public_Variable.D_Start_CurrentDate.ToString("dd") + "_" + Public_Variable.S_ReportName + ".xlsx";
            MailMessage.Attachments.Add(Attachment);

            MailMessage.Body            = Public_Variable.S_EmailContent;

            try
            {
                SmtpClient.Send(MailMessage);
            }
            catch
            {
                SmtpClient.Timeout = 200000;
                SmtpClient.Send(MailMessage); // do it one more time
            }
        }
        
        public void Send_BatchReport(string S_Extract_Path, string Filter_Code, string Filter_Name)
        {
            MailMessage MailMessage = new MailMessage();
            MailMessage.From            = new MailAddress("MRSSupport@gic.com.vn");

            foreach (string To_Recipient in Public_Variable.S_EmailTo)
                MailMessage.To.Add(To_Recipient);
            foreach (string Bcc_Recipient in Public_Variable.S_EmailBCC)
                MailMessage.Bcc.Add(Bcc_Recipient);

            foreach (DataRow DataRow in Public_Variable.DT_EmailBatch.Rows)
                if(DataRow["Filter_Name"].ToString().Equals(Filter_Name))
                    MailMessage.To.Add(DataRow["Email"].ToString());

            //SmtpServer.EnableSsl        = true;
            SmtpClient.Port             = 587;
            SmtpClient.Credentials      = new System.Net.NetworkCredential("MRSSupport", "MRSSupport@123gic");
            MailMessage.IsBodyHtml      = true;
            MailMessage.Subject         = Public_Variable.S_ReportName + "  " + Public_Variable.D_Start_CurrentDate.Day + "/" + Public_Variable.D_Start_CurrentDate.Month + "/" + Public_Variable.D_Start_CurrentDate.Year;
            Attachment Attachment       = new Attachment(S_Extract_Path);
            Attachment.Name             = Public_Variable.D_Start_CurrentDate.Year + Public_Variable.D_Start_CurrentDate.ToString("MM") + Public_Variable.D_Start_CurrentDate.ToString("dd") + "_" + Filter_Name + "_" + Public_Variable.S_ReportName + ".xlsx";
            MailMessage.Attachments.Add(Attachment);

            MailMessage.Body            = Public_Variable.S_EmailContent;
            SmtpClient.Send(MailMessage);
        }

        public void SMTP_Dispose()
        {
            SmtpClient.Dispose();
        }
    }
}

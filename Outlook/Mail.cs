using InteropOutlook = Microsoft.Office.Interop.Outlook;

namespace ServiceSchedule.Outlook
{
    internal class Mail
    {
        internal Mail(InteropOutlook.MailItem mailItem)
        {
            Subject = mailItem.Subject;
            Body = mailItem.Body;
        }

        public string Subject { get; private set; }
        public string Body { get; private set; }
    }
}
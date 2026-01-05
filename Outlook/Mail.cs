using InteropOutlook = Microsoft.Office.Interop.Outlook;

namespace ServiceSchedule.Outlook
{
    internal class Mail
    {
        #region Internal Constructors

        internal Mail(InteropOutlook.MailItem mailItem)
        {
            Subject = mailItem.Subject;
            Body = mailItem.Body;
        }

        #endregion Internal Constructors

        #region Public Properties

        public string Body { get; private set; }
        public string Subject { get; private set; }

        #endregion Public Properties
    }
}
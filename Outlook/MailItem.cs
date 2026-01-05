using System.IO;
using InteropOutlook = Microsoft.Office.Interop.Outlook;

namespace ServiceSchedule.Outlook
{
    internal class MailItem
    {
        #region Private Fields

        private readonly InteropOutlook.MailItem mMail;

        private readonly InteropOutlook.NameSpace mNs;

        #endregion Private Fields

        #region Internal Constructors

        internal MailItem(Account account, string subject, string body, string to)
        {
            mNs = account.GetNamespace()!;
            mMail = (InteropOutlook.MailItem)mNs.Application.CreateItem(InteropOutlook.OlItemType.olMailItem);
            mMail.Subject = subject;
            if (Settings.Default.UseDummyEmail)
            {
                to = Settings.Default.DummyEmail;
            }
            mMail.To = to;
            mMail.Body = body;
        }

        #endregion Internal Constructors

        #region Internal Methods

        internal void AddAttachment(string fileName)
        {
            if (File.Exists(fileName))
            {
                mMail.Attachments.Add(fileName, InteropOutlook.OlAttachmentType.olByValue, Type.Missing, Type.Missing);
            }
        }

        internal void Send(Account account)
        {
            if (account != null)
            {
                InteropOutlook.Account? mailAccount = account.GetAccount();
                string? mailBox = account.GetMailbox();
                if (mailAccount != null)
                    mMail.SendUsingAccount = mailAccount;
                if (mailBox != null)
                    mMail.SentOnBehalfOfName = mailBox;
            }
            mMail.Display();
        }

        #endregion Internal Methods
    }
}
using InteropOutlook = Microsoft.Office.Interop.Outlook;

namespace ServiceSchedule.Outlook
{
    internal class Account
    {
        private readonly InteropOutlook.Account? account;
        private readonly string? mailbox;
        private readonly InteropOutlook.Recipient? recipient;
        private readonly InteropOutlook.NameSpace mNs;

        public Account(InteropOutlook.Account account, InteropOutlook.NameSpace mNs)
        {
            this.account = account;
            this.mNs = mNs;
        }

        public Account(string account, InteropOutlook.NameSpace mNs, InteropOutlook.Recipient rec)
        {
            mailbox = account;
            this.mNs = mNs;
            recipient = rec;
        }

        public void SendMail(string to, string subject, string body)
        {
            MailItem mail = new MailItem(this, subject, body, to);
            mail.Send(this);
        }

        public List<Mail> ReadMailbox()
        {
            List<Mail> mails = new List<Mail>();
            if (recipient != null)
            {
                InteropOutlook.MAPIFolder sharedFolder = mNs.GetSharedDefaultFolder(recipient, InteropOutlook.OlDefaultFolders.olFolderInbox);
                foreach (object item in sharedFolder.Items)
                {
                    if (item is InteropOutlook.MailItem mail)
                    {
                        mails.Add(new Mail(mail));
                    }
                }
            }
            return mails;
        }

        public List<Mail> ReadMailbox(string partial_subject)
        {
            List<Mail> mails = new List<Mail>();
            if (recipient != null)
            {
                InteropOutlook.MAPIFolder sharedFolder = mNs.GetSharedDefaultFolder(recipient, InteropOutlook.OlDefaultFolders.olFolderInbox);
                foreach (object item in sharedFolder.Items)
                {
                    if (item is InteropOutlook.MailItem mail)
                    {
                        if (mail.Subject.Contains(partial_subject))
                        {
                            mails.Add(new Mail(mail));
                        }
                    }
                }
            }
            return mails;
        }

        internal InteropOutlook.Account? GetAccount()
        {
            return account!;
        }

        internal string? GetMailbox()
        {
            return mailbox;
        }

        internal InteropOutlook.NameSpace? GetNamespace()
        {
            return mNs;
        }
    }
}
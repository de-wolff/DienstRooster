using System.Runtime.InteropServices;
using InteropOutlook = Microsoft.Office.Interop.Outlook;

namespace ServiceSchedule.Outlook
{
    internal class Wrapper : IDisposable
    {
        private readonly InteropOutlook.Application mApp;
        private readonly InteropOutlook.NameSpace mNs;

        public Wrapper()
        {
            mApp = new InteropOutlook.Application();
            mNs = mApp.GetNamespace("MAPI");
        }

        public void Dispose()
        {
            Marshal.ReleaseComObject(mApp);
        }

        public Account? OpenAccount(string account)
        {
            List<InteropOutlook.Account> accounts = [.. mNs.Accounts.Cast<InteropOutlook.Account>()];
            if (accounts.Any(a => a.DisplayName == account))
            {
                return new Account(accounts.First(a => a.DisplayName == account), mNs);
            }
            InteropOutlook.Recipient rec = mNs.CreateRecipient(account);
            rec.Resolve();
            if (rec.Resolved)
            {
                return new Account(account, mNs, rec);
            }

            return null;
        }

        internal InteropOutlook.NameSpace GetNamespace()
        {
            return mNs;
        }
    }
}
using System.IO;
using System.Runtime.InteropServices;
using InteropExcel = Microsoft.Office.Interop.Excel;

namespace ServiceSchedule.Excel
{
    internal class ExcelWrapper : IDisposable
    {

        #region Private Fields

        readonly private InteropExcel.Application mApp;

        #endregion Private Fields

        #region Public Constructors

        public ExcelWrapper()
        {
            mApp = new InteropExcel.Application();
        }

        #endregion Public Constructors

        #region Public Methods

        public Workbook? CreateWorkbookWrapper(string file, bool create = true)
        {
            return new Workbook(mApp, file, create);
        }

        public void Dispose()
        {
            mApp.Quit();
            Marshal.ReleaseComObject(mApp);
        }

        public Workbook? OpenWorkbookWrapper(string file)
        {
            if (File.Exists(file))
            {
                return new Workbook(mApp, file);
            }
            return null;
        }

        #endregion Public Methods

    }
}
using System.IO;
using System.Runtime.InteropServices;
using InteropExcel = Microsoft.Office.Interop.Excel;

namespace ServiceSchedule.Excel
{
    internal class ExcelWrapper : IDisposable
    {
        private InteropExcel.Application mApp;

        public ExcelWrapper()
        {
            mApp = new InteropExcel.Application();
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

        public Workbook? CreateWorkbookWrapper(string file, bool create = true)
        {
            return new Workbook(mApp, file, create);
        }
    }
}
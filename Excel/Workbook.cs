using Microsoft.Office.Interop.Excel;
using System.Runtime.InteropServices;

using InteropExcel = Microsoft.Office.Interop.Excel;

namespace ServiceSchedule.Excel
{
    /// <summary>
    /// Represents an Excel workbook, providing functionality to manage worksheets and save changes.
    /// </summary>
    /// <remarks>This class encapsulates an Excel workbook, allowing users to open, create, and manipulate
    /// worksheets. It ensures proper resource management by implementing the <see cref="IDisposable"/> interface.
    /// Instances of this class should be disposed of when no longer needed to release underlying COM
    /// resources.</remarks>
    internal class Workbook : IDisposable
    {
        private InteropExcel.Workbook mWorkbook;
        private bool mWorkbookOpened = false;

        public string Name
        {
            get
            {
                return mWorkbook.Name;
            }
        }
        public string FullName
        {
            get
            {
                return mWorkbook.FullName;
            }
        }

        public Workbook(Application app, string filename, bool Create = false)
        {
            if (Create)
            {
                mWorkbook = app.Workbooks.Add(XlWBATemplate.xlWBATWorksheet);
                mWorkbook.SaveAs(filename);
                mWorkbookOpened = true;
                return;
            }
            try
            {
                mWorkbook = app.Application.Workbooks[filename];
            }
            catch (Exception)
            {
                mWorkbook = app.Workbooks.Open(filename);
                mWorkbookOpened = true;
            }
        }

        public void Dispose()
        {
            if (mWorkbookOpened)
            {
                mWorkbook.Close(false);
                Marshal.ReleaseComObject(mWorkbook);
            }
        }

        public Worksheet? GetWorkSheet(string sheet)
        {
            try
            {
                InteropExcel.Worksheet? worksheet = mWorkbook.Worksheets[sheet] as InteropExcel.Worksheet;
                if (worksheet == null) return null;
                return new Worksheet(worksheet);
            }
            catch (Exception)
            {
                return null;
            }
        }

        public Worksheet? CreateWorkSheet(string sheet)
        {
            try
            {
                InteropExcel.Worksheet? worksheet = mWorkbook.Worksheets.Add() as InteropExcel.Worksheet;
                if (worksheet == null) return null;
                worksheet.Name = sheet;
                return new Worksheet(worksheet);
            }
            catch (Exception)
            {
                return null;
            }
        }

        internal void ExpotToPdf(string filename)
        {
            mWorkbook.ExportAsFixedFormat(XlFixedFormatType.xlTypePDF, filename);
        }

        internal void Save()
        {
            mWorkbook.Close(true);
        }
        internal void Close()
        {
            mWorkbook.Close(false);
        }
    }
}
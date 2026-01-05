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
        #region Private Fields

        private readonly InteropExcel.Workbook mWorkbook;
        private readonly bool mWorkbookOpened = false;

        #endregion Private Fields

        #region Public Constructors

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

        #endregion Public Constructors

        #region Public Properties

        public string FullName
        {
            get
            {
                return mWorkbook.FullName;
            }
        }

        public string Name
        {
            get
            {
                return mWorkbook.Name;
            }
        }

        #endregion Public Properties

        #region Public Methods

        public Worksheet? CreateWorkSheet(string sheet)
        {
            try
            {
                if (mWorkbook.Worksheets.Add() is not InteropExcel.Worksheet worksheet) return null;
                worksheet.Name = sheet;
                return new Worksheet(worksheet);
            }
            catch (Exception)
            {
                return null;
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
                if (mWorkbook.Worksheets[sheet] is not InteropExcel.Worksheet worksheet) return null;
                return new Worksheet(worksheet);
            }
            catch (Exception)
            {
                return null;
            }
        }

        #endregion Public Methods

        #region Internal Methods

        internal void Close()
        {
            mWorkbook.Close(false);
        }

        internal void ExpotToPdf(string filename)
        {
            mWorkbook.ExportAsFixedFormat(XlFixedFormatType.xlTypePDF, filename);
        }

        internal void Save()
        {
            mWorkbook.Close(true);
        }

        #endregion Internal Methods
    }
}
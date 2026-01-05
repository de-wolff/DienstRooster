using System.Runtime.InteropServices;
using InteropExcel = Microsoft.Office.Interop.Excel;

namespace ServiceSchedule.Excel
{
    internal class Worksheet(InteropExcel.Worksheet worksheet) : IDisposable
    {
        #region Private Fields

        private readonly Dictionary<string, int> mHeaders = [];
        private readonly InteropExcel.Worksheet mWorksheet = worksheet;
        // Cache rows: key = sheet row index (1-based), value = object?[] of column values (0-based)
        private Dictionary<int, object?[]>? mRowCache;

        #endregion Private Fields

        #region Public Properties

        public List<string> Headers { get; } = [];

        #endregion Public Properties

        #region Public Methods

        public void Dispose()
        {
            if (mWorksheet != null)
            {
                Marshal.FinalReleaseComObject(mWorksheet);
            }
        }

        public Row? GetRow(int i)
        {
            if (mRowCache != null && mRowCache.TryGetValue(i, out object?[]? values))
            {
                return new Row((object?[])values, mHeaders);
            }

            if (mWorksheet.Rows[i] is not InteropExcel.Range row)
                return null;
            return new Row(row, mHeaders);
        }

        public void ReadHeaders()
        {
            mHeaders.Clear();
            // Build an in-memory cache of the sheet values to avoid COM calls in hot paths
            BuildCacheIfNeeded();

            Row? excelRowWrapper = GetRow(1);
            if (excelRowWrapper != null)
            {
                int i = 1;
                string? result;
                do
                {
                    result = excelRowWrapper.GetString(i++);
                    if (result != null)
                    {
                        mHeaders.Add(result, i - 1);
                        Headers.Add(result);
                    }
                } while (!string.IsNullOrEmpty(result));
            }
        }
        public void SetCellDate(string cellname, DateTime date)
        {
            bool done = false;
            foreach (InteropExcel.Range range in mWorksheet.Names)
            {
                if (range.Name.Equals(cellname))
                {
                    range.Value2 = date;
                    done = true;
                }
            }
            if (!done)
            {
                if (mWorksheet.Parent is InteropExcel.Workbook wb)
                {
                    foreach (InteropExcel.Name name in wb.Names)
                    {
                        if (name.Name.Equals(cellname))
                        {
                            InteropExcel.Range range = name.RefersToRange;
                            range.Value2 = date;
                            done = true;
                        }
                    }
                }
            }
            if (done)
                mWorksheet.Calculate();

            // Invalidate cache when we change values
            if (mRowCache != null)
                mRowCache = null;
        }

        #endregion Public Methods

        #region Internal Methods

        internal void AutoFit()
        {
            mWorksheet.Columns.AutoFit();
        }

        internal void Merge(int rowindex, int height, int colindex, int width)
        {
            mWorksheet.Range[mWorksheet.Cells[rowindex, colindex], mWorksheet.Cells[rowindex + height - 1, colindex + width - 1]].Merge();
        }

        internal void MergeHorizontal(int rowindex, int height, int colindex, int width)
        {
            for (int i = 0; i < height; i++)
            {
                mWorksheet.Range[mWorksheet.Cells[rowindex + i, colindex], mWorksheet.Cells[rowindex + i, colindex + width - 1]].Merge();
            }
        }

        internal void MergeVertical(int rowindex, int height, int colindex, int width)
        {
            for (int i = 0; i < width; i++)
            {
                mWorksheet.Range[mWorksheet.Cells[rowindex, colindex + i], mWorksheet.Cells[rowindex + height - 1, colindex + i]].Merge();
            }
        }

        // C#
        internal void PrintToPdf(string filename)
        {
            mWorksheet.PrintOutEx(Type.Missing, Type.Missing, 1, Type.Missing, "Microsoft Print to PDF", true, true, filename);
        }

        internal void SetColumnWidth(double v)
        {
            mWorksheet.Columns.ColumnWidth = v;
        }

        internal void SetColumnWidth(int index, double v)
        {
            if (mWorksheet.Columns[index] is InteropExcel.Range range)
            {
                range.ColumnWidth = v;
                Marshal.ReleaseComObject(range);
            }
        }

        internal void SetLines()
        {
            var borders = mWorksheet.Columns.Borders;
            borders.LineStyle = InteropExcel.XlLineStyle.xlContinuous;
            borders.Weight = InteropExcel.XlBorderWeight.xlThin;
        }

        internal void SetPrintArea(string header, string footer, bool landScape)
        {
            try
            {
                mWorksheet.PageSetup.CenterHeader = header;
                mWorksheet.PageSetup.Orientation = landScape ? InteropExcel.XlPageOrientation.xlLandscape : InteropExcel.XlPageOrientation.xlPortrait;
                mWorksheet.PageSetup.Zoom = false;
                mWorksheet.PageSetup.FitToPagesTall = 1;
                mWorksheet.PageSetup.FitToPagesWide = 1;
                mWorksheet.PageSetup.CenterFooter = footer;
            }
            catch { }
        }

        #endregion Internal Methods

        #region Private Methods

        private void BuildCacheIfNeeded()
        {
            if (mRowCache != null)
                return;

            mRowCache = [];
            InteropExcel.Range? used = null;
            try
            {
                used = mWorksheet.UsedRange as InteropExcel.Range;
                if (used == null)
                    return;

                if (used.Value2 is object?[,] values2d)
                {
                    int rows = values2d.GetLength(0);
                    int cols = values2d.GetLength(1);
                    for (int r = 1; r <= rows; r++)
                    {
                        object?[] rowVals = new object?[cols];
                        for (int c = 1; c <= cols; c++)
                        {
                            rowVals[c - 1] = values2d[r, c];
                        }
                        // UsedRange is1-based; map to sheet row index
                        int sheetRow = r + (used.Row - 1);
                        mRowCache[sheetRow] = rowVals;
                    }
                }
                else
                {
                    // Single cell case
                    object? single = used.Value2;
                    int r = used.Row;
                    int c = used.Column;
                    object?[] rowVals = new object?[c];
                    // place single value at correct position
                    if (c > 0)
                        rowVals[c - 1] = single;
                    mRowCache[r] = rowVals;
                }
            }
            catch { }
            finally
            {
                if (used != null)
                    Marshal.ReleaseComObject(used);
            }
        }

        #endregion Private Methods
    }
}
using Microsoft.Office.Interop.Excel;
using System.Runtime.InteropServices;

using InteropExcel = Microsoft.Office.Interop.Excel;

namespace ServiceSchedule.Excel
{
    internal class Row : IDisposable
    {
        #region Private Fields

        private readonly object?[]? mCachedValues;
        private readonly Dictionary<string, int> mHeaders;
        private readonly InteropExcel.Range? mRow;

        #endregion Private Fields

        #region Public Constructors

        public Row(InteropExcel.Range row, Dictionary<string, int> headers)
        {
            mRow = row;
            mHeaders = headers;
        }

        // New constructor for cached row data
        public Row(object?[] values, Dictionary<string, int> headers)
        {
            mRow = null;
            mCachedValues = values;
            mHeaders = headers;
        }

        #endregion Public Constructors

        #region Public Methods

        public bool ContainsHeader(string header)
        {
            return mHeaders.ContainsKey(header);
        }

        public void Dispose()
        {
            if (mRow != null)
                Marshal.ReleaseComObject(mRow);
        }

        public int GetColumnIndex(string header)
        {
            if (mHeaders.TryGetValue(header, out int value))
                return value;
            return -1;
        }
        public DateTime? GetDate(string header)
        {
            if (!mHeaders.TryGetValue(header, out int value))
                return null;
            return GetDate(value);
        }

        public DateTime? GetDate(int col)
        {
            if (mCachedValues != null)
            {
                int idx = col - 1;
                if (idx >= 0 && idx < mCachedValues.Length && mCachedValues[idx] != null)
                {
                    var value = mCachedValues[idx];
                    if (value is double d)
                        return DateTime.FromOADate(d);
                    if (value is string s)
                    {
                        if (DateTime.TryParse(s, out DateTime dt))
                            return dt;
                    }
                }
                return null;
            }

            DateTime? result = null;
            if (mRow?.Cells[1, col] is not InteropExcel.Range cell)
                return null;
            try
            {
                object value = cell.Value2;
                if (value != null)
                    if (value is double v)
                    {
                        result = DateTime.FromOADate(v);
                    }
                    else
                    {
                        if (DateTime.TryParse((string)value, out DateTime dt))
                            result = dt;
                    }
                return result;
            }
            finally
            {
                Marshal.ReleaseComObject(cell);
            }
        }

        public int? GetInt(string header)
        {
            if (!mHeaders.TryGetValue(header, out int value))
                return null;
            return GetInt(value);
        }

        public int? GetInt(int col)
        {
            if (mCachedValues != null)
            {
                int idx = col - 1;
                if (idx >= 0 && idx < mCachedValues.Length && mCachedValues[idx] != null)
                {
                    var strresult = mCachedValues[idx]?.ToString();
                    if (int.TryParse(strresult, out int value)) return value;
                }
                return null;
            }

            if (mRow?.Cells[1, col] is not InteropExcel.Range cell)
                return null;
            try
            {
                if (cell.Value == null)
                    return null;
                else
                {
                    var strresult = cell.Value.ToString();
                    if (int.TryParse(strresult, out int value)) return value;
                }
                return null;
            }
            finally
            {
                Marshal.ReleaseComObject(cell);
            }
        }

        public string? GetString(string header)
        {
            if (!mHeaders.TryGetValue(header, out int value))
                return null;
            return GetString(value);
        }

        public string? GetString(int col)
        {
            if (mCachedValues != null)
            {
                int idx = col - 1;
                if (idx >= 0 && idx < mCachedValues.Length && mCachedValues[idx] != null)
                {
                    var str = mCachedValues[idx]?.ToString();
                    return string.IsNullOrEmpty(str) ? null : str;
                }
                return null;
            }

            if (mRow?.Cells[1, col] is not InteropExcel.Range cell)
                return null;
            try
            {
                if (cell.Value != null)
                {
                    var str = cell.Value.ToString();
                    return string.IsNullOrEmpty(str) ? null : str;
                }
                return null;
            }
            finally
            {
                Marshal.ReleaseComObject(cell);
            }
        }

        #endregion Public Methods

        #region Internal Methods

        internal bool GetBool(string header)
        {
            if (!mHeaders.TryGetValue(header, out int value))
                return false;
            return GetBool(value);
        }

        internal void Highlight(string v1)
        {
            if (!mHeaders.TryGetValue(v1, out int value))
                return;
            Highlight(value);
        }

        internal void Highlight(int v1)
        {
            if (mRow?.Cells[1, v1] is InteropExcel.Range cell)
            {
                cell.Interior.Color = XlRgbColor.rgbGreenYellow;
                Marshal.ReleaseComObject(cell);
            }
        }

        internal void SetDate(string v1, DateTime v2)
        {
            if (!mHeaders.TryGetValue(v1, out int value))
                return;
            SetDate(value, v2);
        }

        internal void SetDate(int v1, DateTime v2)
        {
            if (mRow?.Cells[1, v1] is InteropExcel.Range cell)
            {
                cell.Value2 = v2;
                cell.NumberFormat = "dd-MM-yyyy HH:mm";
                Marshal.ReleaseComObject(cell);
            }
        }

        internal void SetRed(string v1)
        {
            if (!mHeaders.TryGetValue(v1, out int value))
                return;
            SetRed(value);
        }

        internal void SetRed(int v1)
        {
            if (mRow?.Cells[1, v1] is InteropExcel.Range cell)
            {
                cell.Font.Color = XlRgbColor.rgbRed;
                Marshal.ReleaseComObject(cell);
            }
        }

        internal void SetValue(string v1, string v2)
        {
            if (!mHeaders.TryGetValue(v1, out int value))
                return;
            if (!mHeaders.ContainsKey(v1))
                return;
            SetValue(value, v2);
        }

        internal void SetValue(int v1, string v2)
        {
            if (mRow?.Cells[1, v1] is InteropExcel.Range cell)
            {
                cell.Value2 = v2;
                Marshal.ReleaseComObject(cell);
            }
        }

        #endregion Internal Methods

        #region Private Methods

        private bool GetBool(int col)
        {
            if (mCachedValues != null)
            {
                int idx = col - 1;
                if (idx >= 0 && idx < mCachedValues.Length && mCachedValues[idx] != null)
                    return !string.IsNullOrEmpty(mCachedValues[idx]?.ToString());
                return false;
            }

            bool result;
            if (mRow?.Cells[1, col] is not InteropExcel.Range cell)
                return false;
            try
            {
                if (cell.Value == null)
                    result = false;
                else
                    result = !string.IsNullOrEmpty(cell.Value.ToString());
                return result;
            }
            finally
            {
                Marshal.ReleaseComObject(cell);
            }
        }

        #endregion Private Methods
    }
}
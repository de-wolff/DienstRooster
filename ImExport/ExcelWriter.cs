using ServiceSchedule.Excel;
using ServiceSchedule.Model;

namespace ServiceSchedule.ImExport
{
    internal static class ExcelWriter
    {
        #region Internal Fields

        internal static readonly string CommentsColumn = Settings.Default.CommentsColumn;
        internal static readonly string EmailColumn = Settings.Default.EmailColumn;
        internal static readonly string NameColumn = Settings.Default.NameColumn;
        internal static readonly string PhoneColumn = Settings.Default.PhoneColumn;
        internal static readonly string ServiceColumn = Settings.Default.DateColumn;

        #endregion Internal Fields

        #region Internal Methods

        internal static void CreatePdf(this Workbook workbook, string filename)
        {
            workbook.ExpotToPdf(filename);
        }

        internal static bool HasPersonalData(this Person thisPerson, ServiceData serviceData)
        {
            foreach (var roleDescription in serviceData.Roles.Reverse<RoleDescription>())
            {
                if (roleDescription.Hide)
                    continue;
                if (roleDescription.Persons.Any(p => p.Person == thisPerson))
                    return true;
            }
            return false;
        }

        internal static void WriteToExcel(this Workbook workbook, ServiceData serviceData, string baseName, string sheetName)
        {
            using Worksheet? ws = workbook.CreateWorkSheet(sheetName);
            if (ws == null)
                return;
            ws.SetColumnWidth(14);
            var row = ws.GetRow(1);
            if (row == null) return;
            row.SetValue(1, Settings.Default.DateColumn);
            row.SetValue(2, CommentsColumn);
            int index = 3;
            foreach (var functiebeschrijving in serviceData.Roles.Reverse<RoleDescription>())
            {
                if (functiebeschrijving.Hide)
                    continue;
                row.SetValue(index++, functiebeschrijving.Role);
            }
            ws.ReadHeaders();
            int rowindex = 2;
            foreach (var service in serviceData.Services)
            {
                var dataRow = ws.GetRow(rowindex++);
                if (dataRow == null) continue;
                dataRow.SetDate(ServiceColumn, service.Date);
                dataRow.SetValue(CommentsColumn, service.Comments ?? string.Empty);
                index = 3;
                foreach (var role in service.Roles)
                {
                    dataRow.SetValue(role.RoleDescription.Role, role.ToString() ?? string.Empty);
                    if (role.Modified)
                    {
                        dataRow.SetRed(role.RoleDescription.Role);
                    }
                }
            }
            ws.AutoFit();
            ws.SetLines();
            ws.SetPrintArea(baseName, DateTime.Now.ToString(), true);
        }

        internal static void WriteToExcel(this Workbook workbook, ServiceData serviceData, Person thisperson, string baseName, string sheetName)
        {
            using Worksheet? ws = workbook.CreateWorkSheet(sheetName);
            if (ws == null)
                return;
            ws.SetColumnWidth(14);
            var row = ws.GetRow(1);
            if (row == null) return;
            row.SetValue(1, Settings.Default.DateColumn);
            row.SetValue(2, CommentsColumn);
            int colIndex = 3;
            List<string> roles = [];

            foreach (var roleDescription in serviceData.Roles.Reverse<RoleDescription>())
            {
                if (roleDescription.Hide)
                    continue;
                if (!roleDescription.Persons.Any(p => p.Person == thisperson))
                    continue;
                row.SetValue(colIndex++, roleDescription.Role);
                roles.Add(roleDescription.Role);
            }
            row.SetValue(colIndex++, "-");
            row.SetValue(colIndex++, NameColumn);
            row.SetValue(colIndex++, EmailColumn);
            row.SetValue(colIndex++, PhoneColumn);

            ws.ReadHeaders();
            var nameIndex = row.GetColumnIndex(NameColumn);
            int rowindex = 2;
            foreach (var service in serviceData.Services)
            {
                int height = (service.Comments ?? string.Empty).Split('\n').Length;
                var dataRow = ws.GetRow(rowindex);
                if (dataRow == null) continue;
                foreach (var role in service.Roles)
                {
                    if (!roles.Contains(role.RoleDescription.Role))
                        continue;
                    string content = role.ToString() ?? string.Empty;
                    height = Math.Max(content.Split('\n').Length, height);
                }
                if (height > 1)
                {
                    ws.MergeVertical(rowindex, height, 1, colIndex - 5);
                }
                dataRow.SetDate(ServiceColumn, service.Date);
                dataRow.SetValue(CommentsColumn, service.Comments ?? string.Empty);
                foreach (var role in service.Roles)
                {
                    string content = role.ToString() ?? string.Empty;
                    dataRow.SetValue(role.RoleDescription.Role, content);
                    if (role.Modified)
                    {
                        dataRow.SetRed(role.RoleDescription.Role);
                    }
                    if (role.GetPersons().Any(p => p == thisperson))
                    {
                        dataRow.Highlight(role.RoleDescription.Role);
                    }
                }
                rowindex += height;
            }
            int maxServiceRowIndex = rowindex;
            rowindex = 2;

            foreach (var roleDescription in serviceData.Roles.Reverse<RoleDescription>())
            {
                if (roleDescription.Hide)
                    continue;
                if (!roles.Contains(roleDescription.Role))
                    continue;
                var roleRow = ws.GetRow(rowindex)!;
                ws.MergeHorizontal(rowindex++, 1, nameIndex, 3);
                roleRow.SetValue(NameColumn, roleDescription.Role);
                foreach (var person in serviceData.Persons)
                {
                    var dataRow = ws.GetRow(rowindex);
                    if (dataRow == null) continue;
                    if (!roleDescription.Persons.Any(p => p.Person == person)) continue;
                    dataRow.SetValue(NameColumn, person.Name);
                    dataRow.SetValue(EmailColumn, person.Email ?? string.Empty);
                    dataRow.SetValue(PhoneColumn, person.Phone ?? string.Empty);
                    rowindex++;
                }
            }
            if (maxServiceRowIndex > rowindex)
            {
                ws.Merge(rowindex, maxServiceRowIndex - rowindex, nameIndex, 3);
                ws.Merge(2, maxServiceRowIndex - 2, nameIndex - 1, 1);
            }
            else
            {
                ws.Merge(maxServiceRowIndex, rowindex - maxServiceRowIndex, 1, nameIndex - 2);
                ws.Merge(2, rowindex - 2, nameIndex - 1, 1);
            }
            ws.AutoFit();
            ws.SetLines();
            ws.SetPrintArea(baseName, DateTime.Now.ToString(), true);
        }

        #endregion Internal Methods
    }
}
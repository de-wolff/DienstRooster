using ServiceSchedule.Excel;
using ServiceSchedule.Model;
using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace ServiceSchedule.ImExport
{
    internal static class PdfCreator
    {
        internal static string? CreatePdf(ServiceData? serviceData, string baseName)
        {
            string baseFile = baseName;
            baseFile += ".xlsx";

            try
            {
                using ExcelWrapper excelWrapper = new ExcelWrapper();
                Workbook? workbook = excelWrapper.CreateWorkbookWrapper(baseFile, true);
                if (serviceData != null && workbook != null)
                {
                    workbook.WriteToExcel(serviceData, baseName, baseName);
                    var filename = workbook.FullName;
                    var pdfName = Path.ChangeExtension(filename, "pdf");
                    workbook.ExpotToPdf(pdfName);
                    workbook.Save();
                    return pdfName;
                }
                return null;
            }
            catch (Exception)
            {
                return null;
            }
            finally
            {
            }

        }
        internal static string? CreatePersonalPdf(this Person person , ServiceData serviceData, string baseName)
        {
            string personalFilename = string.Empty;
            string personalPdfName = string.Empty;
            try
            {
                using ExcelWrapper personalWrapper = new ExcelWrapper();
                Workbook? personalWorkbook = personalWrapper.CreateWorkbookWrapper($"{person.Abbreviation}_{baseName}.xlsx", true);
                if (personalWorkbook != null)
                {
                    personalWorkbook.WriteToExcel(serviceData, person, baseName, baseName);
                    personalFilename = personalWorkbook.FullName;
                    personalPdfName = Path.ChangeExtension(personalFilename, "pdf");
                    personalWorkbook.ExpotToPdf(personalPdfName);
                    personalWorkbook.Close();
                    return personalPdfName;
                }
                return null;
            }
            catch (Exception)
            {
                return null;
            }
            finally
            {
                try
                {
                    File.Delete(personalFilename);
                }
                catch (Exception ex)
                {
                    Debug.WriteLine($"Error deleting file {personalFilename}: {ex.Message}");
                }
            }

        }
    }
}

using ClosedXML.Excel;
using DocumentFormat.OpenXml.Spreadsheet;
using excel_api_test.Models;

namespace excel_api_test.Services
{
    public class ExcelService
    {
        public void SaveToExcel(int operatorId, InterviewData user) 
        {
            string path = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.MyDocuments),
               $"Users {DateTime.Now.ToString("yyyy-MM")}.xlsx");
            XLWorkbook workbook;
            IXLWorksheet worksheet;

            if (!File.Exists(path))
            {
                 workbook = new XLWorkbook();
                worksheet = workbook.Worksheets.Add("Users");
                worksheet.Cell(1, 1).Value = "شماره اوپراتور";
                worksheet.Cell(1, 2).Value = "شماره تماس";
                worksheet.Cell(1, 3).Value = "شهر";
                worksheet.Cell(1, 4).Value = "استان";
                worksheet.Cell(1, 5).Value = "جنسیت";
                worksheet.Cell(1, 6).Value = "ساعت ثبت";
            }
            else 
            { 
                workbook = new XLWorkbook(path);
                worksheet = workbook.Worksheet("Users");
            
            }
            AddRecordToWorksheet(worksheet, operatorId, user);
            workbook.SaveAs(path);
        }

        public void AddRecordToWorksheet(IXLWorksheet worksheet, int operatorId, InterviewData user) 
        {
            int lastrow = worksheet.LastRowUsed()?.RowNumber() ?? 1;
            //interviewList.Add(user);
            //Console.WriteLine($"Number: {user.Number},Province: {user.Province},City: {user.City} , Gender:{user.Gender} , date {DateTime.Now.ToString("HH:mm")}");
            worksheet.Cell(lastrow + 1, 1).Value = operatorId;
            worksheet.Cell(lastrow + 1, 2).Value = user.Number;
            worksheet.Cell(lastrow + 1, 3).Value = user.City;
            worksheet.Cell(lastrow + 1, 4).Value = user.Province;
            worksheet.Cell(lastrow + 1, 5).Value = user.Gender;
            worksheet.Cell(lastrow + 1, 6).Value = DateTime.Now.ToString("HH:mm");
            worksheet.Columns().AdjustToContents();
        }
    }
}

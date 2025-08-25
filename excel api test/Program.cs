using ClosedXML.Excel;
using excel_api_test.Models;
using static System.Runtime.InteropServices.JavaScript.JSType;
namespace excel_api_test
{
    public class Program
    {
        
        public static void Main(string[] args)
        {
            string path = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.MyDocuments),
               $"Users {DateTime.Now.ToString("yyyy-M")}.xlsx");
            List<InterviewData> interviewList = new();
            using var workbook = new XLWorkbook();
            var file = workbook.Worksheets.Add($"Users");
            file.Cell(1, 1).Value = "شماره اوپراتور";
            file.Cell(1, 2).Value = "شماره تماس";
            file.Cell(1, 3).Value = "شهر";
            file.Cell(1, 4).Value = "استان";
            file.Cell(1, 5).Value = "جنسیت";
            file.Cell(1, 6).Value = "ساعت ثبت";
            var builder = WebApplication.CreateBuilder(args);

            // Add services to the container.
            builder.Services.AddAuthorization();

            // Learn more about configuring OpenAPI at https://aka.ms/aspnet/openapi
            builder.Services.AddOpenApi();

            var app = builder.Build();

            // Configure the HTTP request pipeline.
            if (app.Environment.IsDevelopment())
            {
                app.MapOpenApi();
            }

            app.UseHttpsRedirection();

            app.UseAuthorization();
            int operatorid = 1;
            app.MapPost("/submit", (InterviewData user) =>
            {
                int lastrow = file.LastRowUsed()?.RowNumber() ?? 1;
                //interviewList.Add(user);
                //Console.WriteLine($"Number: {user.Number},Province: {user.Province},City: {user.City} , Gender:{user.Gender} , date {DateTime.Now.ToString("HH:mm")}");
                file.Cell(lastrow + 1, 1).Value = operatorid;
                file.Cell(lastrow + 1, 2).Value = user.Number;
                file.Cell(lastrow + 1, 3).Value = user.City;
                file.Cell(lastrow + 1, 4).Value = user.Province;
                file.Cell(lastrow + 1, 5).Value = user.Gender;
                file.Cell(lastrow + 1, 6).Value = DateTime.Now.ToString("HH:mm");
                file.Columns().AdjustToContents();
                workbook.SaveAs(path);
                return Results.Ok(new
                {
                    message = "Data Received successfully",
                    received = user
                });
              
            });
            app.MapGet("/list", () => interviewList);

            

            app.Run();
        }
    }
}

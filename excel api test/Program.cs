using ClosedXML.Excel;
using excel_api_test.Data;
using excel_api_test.Models;
using excel_api_test.Services;
using Microsoft.EntityFrameworkCore.SqlServer;
using Microsoft.EntityFrameworkCore;
using static System.Runtime.InteropServices.JavaScript.JSType;
namespace excel_api_test
{
    public class Program
    {
        
        public static void Main(string[] args)
        {
            
            var builder = WebApplication.CreateBuilder(args);

            builder.Services.AddSingleton<ExcelService>();
            // Add services to the container.
            builder.Services.AddAuthorization();
            builder.Services.AddDbContext<AppDbContext>(options =>
            {
                options.UseSqlServer(builder.Configuration.GetConnectionString("DefaultConnection"))
            });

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
            
            app.MapPost("/submit", (InterviewData user , ExcelService excelService) =>
            {
                int operatorid = 1;
                excelService.SaveToExcel(operatorid, user);
                return Results.Ok(new
                {
                    message = "Data Received successfully",
                    received = user
                });
              
            });
            app.Run();
        }
    }
}

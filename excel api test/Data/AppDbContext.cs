using Microsoft.EntityFrameworkCore;
using excel_api_test.Models;

namespace excel_api_test.Data
{
    public class AppDbContext : DbContext
    {
        public AppDbContext(DbContextOptions<AppDbContext> options) : base(options) { }
        
        public DbSet<InterviewData> Interviews { get; set; }
        public DbSet<ExcelFile> Excelfiles { get; set; }
    }
}

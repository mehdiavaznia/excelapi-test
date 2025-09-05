namespace excel_api_test.Models
{
    public class ExcelFile
    {
        public int Id { get; set; }
        public int Year { get; set; }
        public int Month { get; set; }
        public int Day { get; set; }
        public byte[] Data { get; set; }
        public DateTime CreatedAt { get; set; } = DateTime.Now;
    }
}

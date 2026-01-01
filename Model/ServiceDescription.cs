namespace ServiceSchedule.Model
{
    internal class ServiceDescription
    {
        public bool OnlyRequired { get; set; } = false;
        public DateTime Date { get; set; }
        public string? Comment { get; set; }
        public List<Role> Roles { get; set; } = new List<Role>();
    }
}
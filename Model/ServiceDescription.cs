namespace ServiceSchedule.Model
{
    internal class ServiceDescription
    {
        #region Public Properties

        public string? Comment { get; set; }
        public DateTime Date { get; set; }
        public bool OnlyRequired { get; set; } = false;
        public List<Role> Roles { get; set; } = [];

        #endregion Public Properties
    }
}
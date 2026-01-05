namespace ServiceSchedule.Model
{
    public class PersonDescription
    {
        #region Public Constructors

        public PersonDescription()
        {
            Person = Person.Default;
        }

        #endregion Public Constructors

        #region Public Properties

        public bool Busy { get; init; }
        public bool LocalExcluded { get; set; } = false;
        public bool NoCount { get; init; }
        public int Number { get; set; }
        public Person Person { get; init; }
        public bool Spare { get; init; }
        public int? Sunday { get; init; }

        #endregion Public Properties

        #region Public Methods

        public static bool Contains(List<PersonDescription> personen, string persoon)
        {
            if (personen.Any((p) => p.Person.Abbreviation.Equals(persoon))) return true;
            return false;
        }

        public static PersonDescription Get(List<PersonDescription> personen, string persoon)
        {
            return personen.Where((p) => p.Person.Abbreviation.Equals(persoon)).First();
        }

        #endregion Public Methods
    }
}
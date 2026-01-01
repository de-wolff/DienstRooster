namespace ServiceSchedule.Model
{
    public class PersonDescription
    {
        public PersonDescription()
        {
            Person = Person.Default;
        }

        public Person Person { get; init; }
        public int Number { get; set; }
        public bool Spare { get; init; }
        public bool NoCount { get; init; }
        public bool Busy { get; init; }
        public bool LocalExcluded { get; set; } = false;
        public int? Sunday { get; init; }

        public static bool Contains(List<PersonDescription> personen, string persoon)
        {
            if (personen.Any((p) => p.Person.Abbreviation.Equals(persoon))) return true;
            return false;
        }

        public static PersonDescription Get(List<PersonDescription> personen, string persoon)
        {
            return personen.Where((p) => p.Person.Abbreviation.Equals(persoon)).First();
        }
    }
}
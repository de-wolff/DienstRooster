using System.Text.Json.Serialization;

namespace ServiceSchedule.Model
{
    /// <summary>
    /// Represents a person with identifying and contact information, including name components, abbreviation, and
    /// optional companion.
    /// </summary>
    /// <remarks>The <see cref="Person"/> class provides properties for common personal details such as title,
    /// prefix, surname, abbreviation, phone number, and email address. It also supports comparison and equality
    /// operations based on these properties. The class implements <see cref="IComparable{Person}"/> and <see
    /// cref="IEquatable{Person}"/> to enable sorting and equality checks. Some properties, such as <see
    /// cref="EmptyPersonenList"/>, <see cref="Value"/>, and <see cref="Name"/>, are intended for convenience and may be
    /// excluded from serialization.</remarks>
    public class Person : IComparable<Person>, IEquatable<Person?>
    {
        public static readonly List<Person> emptypersonenlist = [];
        internal static  Person Default { get; } = new Person()
        {
            Surname = "Default",
            Abbreviation = "DEF"
        };

        [JsonIgnore]
        public static List<Person> EmptyPersonenList
        { get { return emptypersonenlist; } }

        public string? Title { get; set; }
        public string? Prefix { get; set; }
        public string Surname { get; set; }
        public string Abbreviation { get; init; }
        public string? Phone { get; set; }
        public string? Email { get; set; }
        public Person? Companion { get; set; } = null;

        [JsonIgnore]
        public string Value => ToString();

        [JsonIgnore]
        public string Name
        { get { if (Title == null) return GetName(); else return Title + " " + GetName(); } }

        public Person()
        {
            Surname = string.Empty;
            Abbreviation = string.Empty;
        }

        private string GetName()
        {
            if (Prefix == null) return Surname; else return Prefix + " " + Surname;
        }

        public override string ToString()
        {
            return GetName();
        }

        public override bool Equals(object? obj)
        {
            if (obj is Person p)
            {
                return p.Surname == Surname && p.Prefix == Prefix && p.Title == Title;
            }
            return base.Equals(obj);
        }

        public bool IsCompanionOrSelf(Person? p)
        {
            if (p == null) return false;
            //            if (afkorting == null) return false;
            //            if (p.afkorting == null) return false;
            if (Abbreviation.Equals(p.Abbreviation)) return true;
            if (Companion == null) return false;
            return p.Abbreviation.Equals(Companion.Abbreviation);
        }

        public int CompareTo(Person? other)
        {
            return Abbreviation.CompareTo(other?.Abbreviation);
        }

        public bool Equals(Person? other)
        {
            return other is not null &&
                   Abbreviation == other.Abbreviation &&
                   Title == other.Title &&
                   Prefix == other.Prefix &&
                   Surname == other.Surname &&
                   Phone == other.Phone &&
                   Email == other.Email;
        }

        public override int GetHashCode()
        {
            return HashCode.Combine(Abbreviation, Title, Prefix, Surname, Phone, Email);
        }

        internal void Assign(Person p)
        {
            Title = p.Title;
            Prefix = p.Prefix;
            Surname = p.Surname;
            Phone = p.Phone;
            Email = p.Email;
        }
    }
}
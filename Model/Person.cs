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
        #region Public Fields

        public static readonly List<Person> emptypersonenlist = [];

        #endregion Public Fields

        #region Public Constructors

        public Person()
        {
            Surname = string.Empty;
            Abbreviation = string.Empty;
        }

        #endregion Public Constructors

        #region Public Properties

        [JsonIgnore]
        public static List<Person> EmptyPersonenList
        { get { return emptypersonenlist; } }

        public string Abbreviation { get; init; }

        public Person? Companion { get; set; } = null;

        public string? Email { get; set; }

        [JsonIgnore]
        public string Name
        { get { if (Title == null) return GetName(); else return Title + " " + GetName(); } }

        public string? Phone { get; set; }

        public string? Prefix { get; set; }

        public string Surname { get; set; }

        public string? Title { get; set; }

        [JsonIgnore]
        public string Value => ToString();

        #endregion Public Properties

        #region Internal Properties

        internal static Person Default { get; } = new Person()
        {
            Surname = "Default",
            Abbreviation = "DEF"
        };

        #endregion Internal Properties

        #region Public Methods

        public int CompareTo(Person? other)
        {
            return Abbreviation.CompareTo(other?.Abbreviation);
        }

        public override bool Equals(object? obj)
        {
            if (obj is Person p)
            {
                return p.Surname == Surname && p.Prefix == Prefix && p.Title == Title;
            }
            return base.Equals(obj);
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

        public bool IsCompanionOrSelf(Person? p)
        {
            if (p == null) return false;
            //            if (afkorting == null) return false;
            //            if (p.afkorting == null) return false;
            if (Abbreviation.Equals(p.Abbreviation)) return true;
            if (Companion == null) return false;
            return p.Abbreviation.Equals(Companion.Abbreviation);
        }

        public override string ToString()
        {
            return GetName();
        }

        #endregion Public Methods

        #region Internal Methods

        internal void Assign(Person p)
        {
            Title = p.Title;
            Prefix = p.Prefix;
            Surname = p.Surname;
            Phone = p.Phone;
            Email = p.Email;
        }

        #endregion Internal Methods

        #region Private Methods

        private string GetName()
        {
            if (Prefix == null) return Surname; else return Prefix + " " + Surname;
        }

        #endregion Private Methods
    }
}
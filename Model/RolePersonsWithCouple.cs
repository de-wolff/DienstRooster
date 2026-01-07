using ServiceSchedule.Helpers;
using System.ComponentModel;
using System.Text.Json.Serialization;

namespace ServiceSchedule.Model
{
    /// <summary>
    /// Represents a role that manages a collection of <see cref="Person"/> objects, providing functionality for
    /// tracking, updating, and notifying changes to the associated persons. The first two persons are considered a couple.
    /// </summary>
    /// <remarks><para> <see cref="RolePersonsWithCouple"/> extends the <see cref="Role"/> class to support scenarios
    /// where a role is associated with one or more persons. It implements <see cref="INotifyPropertyChanged"/> to
    /// notify clients of property changes, enabling data binding and UI updates. </para> <para> The class maintains
    /// both the current set of persons assigned to the role and the complete set of available persons, supporting
    /// exclusion logic and modification tracking. It also provides mechanisms to update the underlying collection and
    /// to notify listeners when changes occur. </para>
    /// <para>
    /// In essence, the first two persons in the <see cref="Persons"/> list are treated as a couple what is the only difference with <see cref="RolePersons"/>.
    /// </para></remarks>
    internal class RolePersonsWithCouple : Role, INotifyPropertyChanged
    {
        #region Private Fields

        private bool _modified;
        private List<Container<Person>>? container;

        #endregion Private Fields

        #region Public Constructors

        public RolePersonsWithCouple()
        {
            Service = Service.Default;
            RoleDescription = RoleDescription.Default;
        }

        #endregion Public Constructors

        #region Public Events

        public event PropertyChangedEventHandler? PropertyChanged;

        #endregion Public Events

        #region Public Properties

        public override List<Person> AllPersons { get; set; } = [];

        [JsonIgnore]
        public override IEnumerable<Person> AvailablePersons => AllPersons.Where(p => !GetExcluded().Contains(p));

        [JsonIgnore]
        public List<Container<Person>>? Container
        {
            get
            {
                container ??= Container<Person>.FromList(Persons, (_old, _new) =>
                    {
                        PersonDescription? p = RoleDescription.GetPersonDescription(_old);
                        if (p != null) p.Number--;
                        p = RoleDescription.GetPersonDescription(_new);
                        if (p != null) p.Number++;
                        Modified = true;
                        PropertyChanged?.Invoke(this, new PropertyChangedEventArgs(nameof(base.StringValue)));
                        ExcludeChanged();
                    });
                return container;
            }
        }

        [JsonIgnore]
        public override bool IsFilled => Persons.Count >= RoleDescription.Number;

        [JsonPropertyOrder(99)]
        public override bool Modified
        {
            get => _modified;
            set
            {
                _modified = value;
                PropertyChanged?.Invoke(this, new PropertyChangedEventArgs(nameof(Modified)));
            }
        }

        [JsonPropertyName("CouplePersons")]
        public List<Person> Persons { get; set; } = [];
        public override RoleDescription RoleDescription { get; set; }
        public override Service Service { get; set; }

        #endregion Public Properties

        #region Public Methods

        public List<Person> GetExcluded()
        {
            List<Person> excluded = [];
            foreach (var role in Service.Roles)
            {
                if (RoleDescription.Exclude.Contains(role.RoleDescription))
                {
                    foreach (Person p in role.GetPersons())
                    {
                        if (excluded.Contains(p))
                            continue;
                        excluded.Add(p);
                    }
                }
            }
            return excluded;
        }

        public override IEnumerable<Person> GetPersons()
        {
            foreach (var p in Persons)
            { yield return p; }
        }

        public override void RaisePropertyChanged(string propertyName)
        {
            PropertyChanged?.Invoke(this, new PropertyChangedEventArgs(propertyName));
        }

        public override string ToString()
        {
            return Persons.Count != 0 ? string.Join("\n", Persons) : "<onbekend>";
        }

        #endregion Public Methods

        #region Internal Methods

        internal void CalculatePersons(IEnumerable<Person> persons)
        {
            foreach (var p in persons)
            {
                if (PersonDescription.Contains(RoleDescription.Persons, p.Abbreviation))
                {
                    AllPersons.Add(p);
                }
            }
        }

        internal IEnumerable<Person>? ExcludePersons(Service d, IEnumerable<Person> persons)
        {
            foreach (Person p in persons)
            {
                yield return p;
            }
            foreach (Role role in d.Roles)
            {
                if (RoleDescription.Exclude.Contains(role.RoleDescription))
                {
                    foreach (Person p in role.GetPersons())
                    {
                        if (AllPersons.Contains(p))
                        { // move p to tail
                            AllPersons.Remove(p);
                            AllPersons.Add(p);
                        }
                        yield return p;
                        if (p.Companion != null)
                            yield return p.Companion;
                    }
                }
            }
        }

        #endregion Internal Methods

        #region Private Methods

        private void ExcludeChanged()
        {
            if (Service != null)
            {
                foreach (var role in Service.Roles)
                {
                    if (RoleDescription.Exclude.Contains(role.RoleDescription))
                    {
                        role.RaisePropertyChanged(nameof(AvailablePersons));
                    }
                }
            }
        }

        #endregion Private Methods
    }
}
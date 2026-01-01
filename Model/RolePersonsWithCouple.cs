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
        private List<Container<Person>>? container;
        private bool _modified;

        public event PropertyChangedEventHandler? PropertyChanged;
        [JsonPropertyName("CouplePersons")]
        public List<Person> Persons { get; set; } = new List<Person>();

        [JsonIgnore]
        public override bool IsFilled => Persons.Count != 0;

        public override RoleDescription RoleDescription { get; set; }
        public override List<Person> AllPersons { get; set; } = new List<Person>();

        [JsonIgnore]
        public List<Container<Person>>? Container
        {
            get
            {
                if (container == null)
                {
                    container = Container<Person>.FromList(Persons, (_old, _new) =>
                    {
                        PersonDescription? p = RoleDescription.GetPersonDescription(_old);
                        if (p != null) p.Number--;
                        p = RoleDescription.GetPersonDescription(_new);
                        if (p != null) p.Number++;
                        Modified = true;
                        PropertyChanged?.Invoke(this, new PropertyChangedEventArgs(nameof(base.StringValue)));
                        ExcludeChanged();
                    });
                }
                return container;
            }
        }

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

        public override bool Modified
        {
            get => _modified;
            set
            {
                _modified = value;
                PropertyChanged?.Invoke(this, new PropertyChangedEventArgs(nameof(Modified)));
            }
        }

        public override Service Service { get; init; }

        [JsonIgnore]
        public override IEnumerable<Person> AvailablePersons => AllPersons.Where(p => !GetExcluded().Contains(p));

        private IList<Person> GetExcluded()
        {
            List<Person> excluded = new List<Person>();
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

        public RolePersonsWithCouple()
        {
            RoleDescription = RoleDescription.Default;
            Service = Service.Default;
        }

        public override string ToString()
        {
            return IsFilled ? string.Join("\n", Persons) : "<onbekend>";
        }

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

        public override IEnumerable<Person> GetPersons()
        {
            foreach (var p in Persons)
            { yield return p; }
        }

        public override void RaisePropertyChanged(string propertyName)
        {
            PropertyChanged?.Invoke(this, new PropertyChangedEventArgs(propertyName));
        }
    }
}
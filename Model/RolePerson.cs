using System.ComponentModel;
using System.Text.Json.Serialization;

namespace ServiceSchedule.Model
{
    /// <summary>
    /// Represents a role that is assigned to a specific <see cref="Person"/> within a <see cref="Service"/>.
    /// </summary>
    /// <remarks><para> <see cref="RolePerson"/> extends <see cref="Role"/> to associate a single person with
    /// a role instance, supporting property change notifications and tracking of available and excluded persons for
    /// assignment. </para> <para> This class implements <see cref="INotifyPropertyChanged"/> to notify clients when
    /// property values change, which is useful for data binding scenarios. </para></remarks>
    public class RolePerson : Role, INotifyPropertyChanged
    {
        private bool _modified;
        private Person? _person;

        public event PropertyChangedEventHandler? PropertyChanged;
        /// <summary>
        /// Gets or sets the associated <see cref="Person"/> for this instance.
        /// </summary>
        /// <remarks>Changing the value of this property updates the related <see
        /// cref="PersonDescription"/> counters in <see cref="RoleDescription"/>, if available.  Setting this property
        /// may affect the state of the object and mark it as modified.</remarks>
        public Person? Person
        {
            get => _person;
            set
            {
                if (RoleDescription != null)
                {
                    if (_person != null)
                    {
                        PersonDescription? p = RoleDescription.GetPersonDescription(_person);
                        if (p != null)
                            p.Number--;
                    }
                    if (value != null)
                    {
                        PersonDescription? p = RoleDescription.GetPersonDescription(value);
                        if (p != null)
                            p.Number++;
                    }
                }
                _person = value;
                ExcludeChanged();
                Modified = true;
            }
        }
        /// <summary>
        /// Raises a property changed notification for the <see cref="AvailablePersons"/> property on roles whose
        /// descriptions are included in the exclusion list.
        /// </summary>
        /// <remarks>This method iterates through all roles in the associated <c>Service</c> and triggers
        /// a property change notification for <c>AvailablePersons</c> on each role whose description matches an entry
        /// in <c>RoleDescription.Exclude</c>. No action is taken if <c>Service</c> is <see langword="null"/>.</remarks>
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


        [JsonIgnore]
        public override bool IsFilled => Person != null;

        public override RoleDescription RoleDescription { get; set; }
        public override List<Person> AllPersons { get; set; } = new List<Person>();

        [JsonIgnore]
        public override IEnumerable<Person> AvailablePersons => AllPersons.Where(p => !GetExcluded().Contains(p));

        public override bool Modified
        {
            get => _modified;
            set
            {
                _modified = value;
                PropertyChanged?.Invoke(this, new PropertyChangedEventArgs(nameof(Modified)));
            }
        }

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

        public override Service Service { get; init; }

        public override IEnumerable<Person> GetPersons()
        {
            if (Person != null)
            {
                yield return Person;
            }
        }

        public RolePerson()
        {
            RoleDescription = RoleDescription.Default;
            Service = Service.Default;
        }

        public override string ToString()
        {
            return Person?.ToString() ?? "<onbekend>";
        }

        internal void CalculatePersons(IEnumerable<Person> persons)
        {
            AllPersons = new List<Person>();
            foreach (var p in persons)
            {
                if (PersonDescription.Contains(RoleDescription.Persons, p.Abbreviation))
                {
                    AllPersons.Add(p);
                }
            }
        }

        internal IEnumerable<Person>? ExcludePersons(Service d)
        {
            foreach (var role in d.Roles)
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
                    }
                }
            }
        }
        public override void RaisePropertyChanged(string propertyName)
        {
            PropertyChanged?.Invoke(this, new PropertyChangedEventArgs(propertyName));
        }

    }
}
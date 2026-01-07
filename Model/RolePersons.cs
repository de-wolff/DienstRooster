using ServiceSchedule.Helpers;
using System.ComponentModel;
using System.Text.Json.Serialization;

namespace ServiceSchedule.Model
{
    /// <summary>
    /// Represents a role that manages a collection of <see cref="Person"/> objects, providing functionality for
    /// tracking, updating, and notifying changes to the associated persons.
    /// </summary>
    /// <remarks><para> <see cref="RolePersons"/> extends the <see cref="Role"/> class to support scenarios
    /// where a role is associated with one or more persons. It implements <see cref="INotifyPropertyChanged"/> to
    /// notify clients of property changes, enabling data binding and UI updates. </para> <para> The class maintains
    /// both the current set of persons assigned to the role and the complete set of available persons, supporting
    /// exclusion logic and modification tracking. It also provides mechanisms to update the underlying collection and
    /// to notify listeners when changes occur. </para></remarks>
    internal class RolePersons : Role, INotifyPropertyChanged
    {
        #region Private Fields

        private bool _modified;
        private List<Container<Person>>? container;

        #endregion Private Fields

        #region Public Constructors

        /// <summary>
        /// Initializes a new instance of the <see cref="RolePersons"/> class.
        /// </summary>
        /// <remarks>Use this constructor to create a new <see cref="RolePersons"/> object with default
        /// property values.</remarks>
        public RolePersons()
        {
            Service = Service.Default;
            RoleDescription = RoleDescription.Default;
        }

        #endregion Public Constructors

        #region Public Events

        public event PropertyChangedEventHandler? PropertyChanged;

        #endregion Public Events

        #region Public Properties

        /// <summary>
        /// Gets or sets the collection of all persons capable for this role.
        /// </summary>
        public override List<Person> AllPersons { get; set; } = [];

        /// <summary>
        /// Gets the collection of persons that are currently available, excluding those that have been marked as
        /// excluded because they are in a conflicting role
        /// </summary>
        /// <remarks>The returned collection is dynamically filtered from <see cref="AllPersons"/> and
        /// does not include any persons present in the excluded set.</remarks>
        [JsonIgnore]
        public override IEnumerable<Person> AvailablePersons => AllPersons.Where(p => !GetExcluded().Contains(p));

        /// <summary>
        /// Gets the container that manages the collection of <see cref="Person"/> objects.
        /// </summary>
        /// <remarks>The container provides additional functionality for handling the underlying list of
        /// <see cref="Person"/> instances, such as change tracking and event notification. The container is initialized
        /// on first access and may be <see langword="null"/> if not yet created.</remarks>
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

        /// <summary>
        /// Gets or sets the collection of persons associated with this instance.
        /// </summary>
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

        /// <summary>
        /// Adds each <see cref="Person"/> from the specified collection to the <c>AllPersons</c> list if the person's
        /// abbreviation is included in the <c>RoleDescription.Persons</c> set.
        /// </summary>
        /// <param name="persons">The collection of <see cref="Person"/> objects to evaluate and potentially add to the <c>AllPersons</c>
        /// list. Cannot be null.</param>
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

        /// <summary>
        /// Returns a sequence of <see cref="Person"/> objects, including the original collection and any additional
        /// persons associated with roles in the specified service that are marked for exclusion.
        /// </summary>
        /// <remarks>Persons associated with excluded roles are appended to the result, and their
        /// companions are also included if available. The method preserves the order of the original <paramref
        /// name="persons"/> collection and appends excluded persons and their companions in the order they are
        /// encountered.</remarks>
        /// <param name="d">The <see cref="Service"/> instance whose roles are evaluated for exclusion criteria.</param>
        /// <param name="persons">The initial collection of <see cref="Person"/> objects to include in the result.</param>
        /// <returns>An <see cref="IEnumerable{Person}"/> containing the original persons and any persons (and their companions,
        /// if present) associated with roles in <paramref name="d"/> whose role descriptions are marked for exclusion.</returns>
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

        /// <summary>
        /// Raises the <c>PropertyChanged</c> event for the <c>AvailablePersons</c> property on all roles whose
        /// descriptions are included in the exclusion list.
        /// </summary>
        /// <remarks>This method checks each role in the associated service and triggers a property change
        /// notification for <c>AvailablePersons</c> if the role's description matches an entry in the exclusion list.
        /// This is typically used to update data bindings or UI elements that depend on the <c>AvailablePersons</c>
        /// property.</remarks>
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
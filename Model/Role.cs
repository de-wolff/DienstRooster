using System.ComponentModel;
using System.Text.Json.Serialization;

namespace ServiceSchedule.Model
{
    [JsonDerivedType(typeof(RoleName), typeDiscriminator: "Name")]
    [JsonDerivedType(typeof(RolePerson), typeDiscriminator: "Person")]
    [JsonDerivedType(typeof(RolePersons), typeDiscriminator: "Persons")]
    [JsonDerivedType(typeof(RoleMerged), typeDiscriminator: "Roles")]
    [JsonDerivedType(typeof(RolePersonsWithCouple), typeDiscriminator: "CouplePersons")]
    [JsonDerivedType(typeof(RoleBinary), typeDiscriminator: "Value")]
    public abstract class Role
    {
        #region Public Properties

        /// <summary>
        /// Gets or sets the collection of all persons available for this role
        /// </summary>
        public abstract List<Person> AllPersons { get; set; }

        /// <summary>
        /// Gets the collection of persons currently available for selection or processing.
        /// </summary>
        public abstract IEnumerable<Person> AvailablePersons { get; }

        /// <summary>
        /// Gets a value indicating whether the role has a value.
        /// </summary>
        public abstract bool IsFilled { get; }

        /// <summary>
        /// Gets or sets a value indicating whether the object has been modified since it was last saved or loaded.
        /// </summary>
        public abstract bool Modified { get; set; }
        public abstract RoleDescription RoleDescription { get; set; }

        /// <summary>
        /// Gets the service associated with the current instance.
        /// </summary>
        public abstract Service Service { get; set; }
        [JsonIgnore]
        public string? StringValue => ToString();

        #endregion Public Properties

        #region Public Methods

        /// <summary>
        /// Retrieves a collection of all <see cref="Person"/> instances currently selected for this role.
        /// </summary>
        /// <returns>An <see cref="IEnumerable{T}"/> containing all available <see cref="Person"/> objects. The collection may be
        /// empty if no persons are present.</returns>
        public abstract IEnumerable<Person> GetPersons();

        /// <summary>
        /// Raises the <see cref="INotifyPropertyChanged.PropertyChanged"/> event for the specified property.
        /// </summary>
        /// <remarks>Call this method from within a property's setter to notify listeners that the
        /// property's value has changed. This is typically used to support data binding scenarios in
        /// applications.</remarks>
        /// <param name="propertyName">The name of the property that changed. This value cannot be <see langword="null"/> or an empty string.</param>
        public abstract void RaisePropertyChanged(string propertyName);
        public void UpdatePersons(List<Person> persons)
        {
            List<Person> shadow = [.. AllPersons];
            AllPersons.Clear();
            foreach (var person in shadow)
            {
                var p = persons.Where(pr => pr.Abbreviation == person.Abbreviation).FirstOrDefault();
                if (p != null)
                {
                    AllPersons.Add(p);
                }
            }
        }

        #endregion Public Methods
    }
}
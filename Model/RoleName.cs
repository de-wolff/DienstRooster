using System.ComponentModel;
using System.Text.Json.Serialization;

namespace ServiceSchedule.Model
{
    /// <summary>
    /// Represents a role with a name and associated persons, supporting property change notifications.
    /// </summary>
    /// <remarks> <para> The <see cref="RoleName"/> class extends <see cref="Role"/> and implements <see
    /// cref="INotifyPropertyChanged"/> to provide notification when property values change. It manages a named role,
    /// tracks modification state, and maintains a list of associated persons. </para> <para> Property changes to <see
    /// cref="Name"/> and <see cref="Modified"/> raise the <see cref="PropertyChanged"/> event, enabling data binding
    /// scenarios. </para> </remarks>
    internal class RoleName : Role, INotifyPropertyChanged
    {
        #region Private Fields

        private bool _modified;
        private string? _name;

        #endregion Private Fields

        #region Public Constructors

        public RoleName()
        {
            Service = Service.Default;
            RoleDescription = RoleDescription.Default;
        }

        #endregion Public Constructors

        #region Public Events

        public event PropertyChangedEventHandler? PropertyChanged;

        #endregion Public Events

        #region Public Properties

        [JsonIgnore]
        public override List<Person> AllPersons { get; set; } = [];

        [JsonIgnore]
        public override IEnumerable<Person> AvailablePersons => AllPersons;

        [JsonIgnore]
        public override bool IsFilled => !string.IsNullOrEmpty(Name);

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

        public string? Name
        {
            get => _name;
            set
            {
                _name = value;
                Modified = true;
                PropertyChanged?.Invoke(this, new PropertyChangedEventArgs(nameof(Name)));
                PropertyChanged?.Invoke(this, new PropertyChangedEventArgs(nameof(base.StringValue)));
            }
        }
        public override RoleDescription RoleDescription { get; set; }
        public override Service Service { get; set; }

        #endregion Public Properties

        #region Public Methods

        public override IEnumerable<Person> GetPersons()
        { return Person.EmptyPersonenList; }
        public override void RaisePropertyChanged(string propertyName)
        {
            PropertyChanged?.Invoke(this, new PropertyChangedEventArgs(propertyName));
        }

        public override string ToString()
        {
            return Name ?? "<onbekend>";
        }

        #endregion Public Methods
    }
}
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
        private string? _name;
        private bool _modified;

        public event PropertyChangedEventHandler? PropertyChanged;

        public string? Name
        {
            get => _name;
            set
            {
                _name = value;
                Modified = true;
                PropertyChanged?.Invoke(this, new PropertyChangedEventArgs(nameof(Name)));
            }
        }

        [JsonIgnore]
        public override List<Person> AllPersons { get; set; } = [];

        [JsonIgnore]
        public override bool IsFilled => !string.IsNullOrEmpty(Name);

        public override RoleDescription RoleDescription { get; set; }

        public override bool Modified
        {
            get => _modified;
            set
            {
                _modified = value;
                PropertyChanged?.Invoke(this, new PropertyChangedEventArgs(nameof(Modified)));
            }
        }

        public override Service Service { get; set; }
        [JsonIgnore]
        public override IEnumerable<Person> AvailablePersons => AllPersons;


        public override IEnumerable<Person> GetPersons()
        { return Person.EmptyPersonenList; }

        public RoleName()
        {
            Service = Service.Default;
            RoleDescription = RoleDescription.Default;
        }

        public override string ToString()
        {
            return Name ?? "<onbekend>";
        }
        public override void RaisePropertyChanged(string propertyName)
        {
            PropertyChanged?.Invoke(this, new PropertyChangedEventArgs(propertyName));
        }
    }
}
using System.ComponentModel;
using System.Text.Json.Serialization;

namespace ServiceSchedule.Model
{
    internal class RoleBinary : Role, INotifyPropertyChanged
    {
        #region Private Fields

        private bool _modified;
        private bool _value;

        #endregion Private Fields

        #region Public Constructors

        public RoleBinary()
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

        public override bool IsFilled => true;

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

        public override RoleDescription RoleDescription { get; set; }

        public override Service Service { get; set; }

        public bool Value
        {
            get => _value;
            set
            {
                _value = value;
                Modified = true;
                PropertyChanged?.Invoke(this, new PropertyChangedEventArgs(nameof(base.StringValue)));
            }
        }

        #endregion Public Properties

        #region Public Methods

        public override IEnumerable<Person> GetPersons()
        {
            foreach (var p in RoleDescription.Persons)
            {
                yield return p.Person;
            }
        }

        public override void RaisePropertyChanged(string propertyName)
        {
            PropertyChanged?.Invoke(this, new PropertyChangedEventArgs(propertyName));
        }

        public override string ToString()
        {
            return Value ? RoleDescription.Role : string.Empty;
        }

        #endregion Public Methods
    }
}
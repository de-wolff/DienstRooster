using System.ComponentModel;
using System.Text.Json.Serialization;

namespace ServiceSchedule.Model
{
    internal class RoleBinary : Role, INotifyPropertyChanged
    {
        private bool _value;
        private bool _modified;

        public event PropertyChangedEventHandler? PropertyChanged;

        public bool Value
        {
            get => _value;
            set
            {
                _value = value;
                Modified = true;
            }
        }

        [JsonIgnore]
        public override List<Person> AllPersons { get; set; } = [];

        public override bool IsFilled => true;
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
        public RoleBinary()
        {
            Service = Service.Default;
            RoleDescription = RoleDescription.Default;
        }

        public override string ToString()
        {
            return Value ? RoleDescription.Role : string.Empty;
        }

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
    }
}
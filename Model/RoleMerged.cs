using System.ComponentModel;
using System.Text;
using System.Text.Json.Serialization;

namespace ServiceSchedule.Model
{
    /// <summary>
    /// The purpose of this role is to merge multiple roles into one for display purposes.
    /// </summary>
    internal class RoleMerged : Role, INotifyPropertyChanged
    {
        #region Private Fields

        private static readonly string[] superscript = ["¹", "²", "³", "", "*"];
        private List<Role>? _roles;

        #endregion Private Fields

        #region Public Constructors

        public RoleMerged()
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

        public override IEnumerable<Person> AvailablePersons => AllPersons;

        [JsonIgnore]
        public override bool IsFilled
        {
            get
            {
                return Roles?.All(r => r.IsFilled) ?? false;
            }
        }
        public override RoleDescription RoleDescription { get; set; }

        public List<Role>? Roles
        {
            get
            {
                _roles = [.. GetRoles()];
                return _roles;
            }
        }

        public override Service Service { get; set; }
        /// <summary>
        /// Last public property because of side-effects of Json-Deserializer
        /// </summary>
        [JsonPropertyName("Modified")]
        public override bool ZModified
        {
            get
            {
                return Roles?.Any(r => r.ZModified) ?? false;
            }
            set
            {
            }
        }


        #endregion Public Properties

        #region Public Methods

        public override IEnumerable<Person> GetPersons()
        {
            List<Person> yielded = [];
            if (Roles != null)
            {
                foreach (var role in Roles)
                {
                    foreach (var person in role.GetPersons())
                    {
                        if (yielded.Contains(person))
                            continue;
                        yielded.Add(person);
                        yield return person;
                    }
                }
            }
        }

        public override void RaisePropertyChanged(string propertyName)
        {
            PropertyChanged?.Invoke(this, new PropertyChangedEventArgs(propertyName));
        }

        public override string ToString()
        {
            StringBuilder sb = new();
            List<Person> yielded = [];
            int count = 0;
            if (Roles != null)
            {
                foreach (var role in Roles)
                {
                    string append = string.Empty;
                    if (role.RoleDescription.Description != null)
                    {
                        append = superscript[count];
                        count++;
                    }
                    foreach (var person in role.GetPersons())
                    {
                        if (yielded.Contains(person))
                            continue;
                        sb.Append($"{person}");
                        sb.AppendLine(append);
                        yielded.Add(person);
                    }
                }
            }

            return sb.ToString();
        }

        #endregion Public Methods

        #region Private Methods
        /// <summary>
        /// Get all roles that are merged in this role.
        /// </summary>
        /// <returns>All roles that are merged in this role</returns>
        /// <remarks> as a side effect this will propagate property changed events from those roles <remarks>
        private IEnumerable<Role> GetRoles()
        {
            foreach (var rd in RoleDescription.Merge)
            {
                var role = Service.Roles.FirstOrDefault(r => r.RoleDescription == rd);
                if (role != null)
                {
                    if (role is INotifyPropertyChanged inpc)
                    {
                        inpc.PropertyChanged += (s, e) =>
                        {
                            if (e.PropertyName == nameof(ZModified) || e.PropertyName == nameof(IsFilled))
                            {
                                RaisePropertyChanged(e.PropertyName!);
                            }
                        };
                    }
                    yield return role;
                }
            }
        }

        #endregion Private Methods
    }
}
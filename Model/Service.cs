using System.Collections.ObjectModel;
using System.ComponentModel;
using System.Text.Json.Serialization;

namespace ServiceSchedule.Model
{
    public class Service : INotifyPropertyChanged
    {
        private string? _comment;
        private DateTime _date;
        private bool _commentModified;
        private bool _dateModified;
        private bool modified;
        private ObservableCollection<Role> roles = [];
        internal static Service Default { get; } = new Service();

        public Service()
        {
        }

        public event PropertyChangedEventHandler? PropertyChanged;
        /// <summary>
        /// Adds the specified collection of roles to the current set, ignoring any roles that are already present.
        /// </summary>
        /// <param name="roles">The collection of <see cref="Role"/> objects to add. Cannot be null.</param>
        public void Add(IEnumerable<Role> roles)
        {
            foreach (var role in roles)
            {
                if (!Roles.Contains(role))
                {
                    Roles.Add(role);
                }
            }
        }
        /// <summary>
        /// Gets a collection representing the current service roles, with each item indicating whether the
        /// corresponding role is active. This is used primarily for UI binding to display and manage role assignments.
        /// </summary>
        /// <remarks>The returned collection contains one <see cref="ServiceRole"/> instance for each role
        /// description in <c>ServiceDataRoles</c>, ordered in reverse.  Each <see cref="ServiceRole"/> indicates
        /// whether the role is currently active for this service.</remarks>
        // HACK: This property depends on the ServiceDataRoles that is filled in MainWindow.xaml.cs
        [JsonIgnore]
        public ObservableCollection<ServiceRole> ActiveColumns
        {
            get
            {
                ObservableCollection<ServiceRole> result = new ObservableCollection<ServiceRole>();
                var roles = ServiceDataRoles as IEnumerable<RoleDescription>;
                if (roles != null)
                {
                    foreach (RoleDescription rd in roles.Reverse())
                    {
                        Role? role = Roles.Where(r => r.RoleDescription == rd).FirstOrDefault();
                        result.Add(new ServiceRole() { Active = (role != null), Role = role, Service = this, Description = rd });
                    }
                }
                return result;
            }
        }

        [JsonIgnore]
        public List<RoleDescription>? ServiceDataRoles { get; set; }

        public string? Comment
        {
            get => _comment;
            set
            {
                _comment = value;
                PropertyChanged?.Invoke(this, new PropertyChangedEventArgs(nameof(Comment)));
                CommentModified = true;
            }
        }

        public bool CommentModified
        {
            get => _commentModified;
            set
            {
                _commentModified = value;
                PropertyChanged?.Invoke(this, new PropertyChangedEventArgs(nameof(CommentModified)));
            }
        }

        public DateTime Date
        {
            get => _date;
            set
            {
                _date = value;
                PropertyChanged?.Invoke(this, new PropertyChangedEventArgs(nameof(Date)));
                DateModified = true;
            }
        }

        public bool DateModified
        {
            get => _dateModified;
            set
            {
                _dateModified = value;
                PropertyChanged?.Invoke(this, new PropertyChangedEventArgs(nameof(DateModified)));
            }
        }

        public override string ToString()
        {
            return Date.ToString();
        }

        internal void Exclude(Person person)
        {
            foreach (var role in Roles)
            {
                if (role.AllPersons.Contains(person))
                {
                    role.AllPersons.Remove(person);
                }
            }
        }

        internal void SetPreference(Person person)
        {
            foreach (var role in Roles)
            {
                if (role.AllPersons.Contains(person))
                {
                    role.AllPersons.Remove(person);
                    role.AllPersons.Insert(0, person);
                }
            }
        }

        internal Service Clone()
        {
            // Create a new instance of Service
            var clonedService = new Service
            {
                // Copy properties from the current instance to the new instance
                _comment = _comment,
                _date = _date,
                _commentModified = _commentModified,
                _dateModified = _dateModified,
                modified = modified,
                roles = new ObservableCollection<Role>(roles),
                // Add any other properties that need to be cloned
            };

            // Clone the ServiceDataRoles if it is not null
            if (ServiceDataRoles != null)
            {
                clonedService.ServiceDataRoles = new List<RoleDescription>(ServiceDataRoles);
            }

            return clonedService;
        }

        public ObservableCollection<Role> Roles
        {
            get => roles;
            set
            {
                roles = value;
                PropertyChanged?.Invoke(this, new PropertyChangedEventArgs(nameof(Roles)));
                PropertyChanged?.Invoke(this, new PropertyChangedEventArgs(nameof(ActiveColumns)));
            }
        }

        [JsonIgnore]
        public int ZondagNr
        {
            get
            {
                if (Date.DayOfWeek == DayOfWeek.Sunday)
                {
                    return Date.Day / 7 + 1;
                }
                return 0;
            }
        }

        public string? Comments
        {
            get
            {
                return (string.Join("\n", Roles.Where(f => f is RoleBinary).Cast<RoleBinary>().Select(f => f.RoleDescription.Comment)) + "\n" + Comment).Trim();
            }
        }

        [JsonIgnore]
        public bool Modified
        {
            get => modified;
            set
            {
                modified = value;
                PropertyChanged?.Invoke(this, new PropertyChangedEventArgs(nameof(Modified)));
            }
        }
    }
}
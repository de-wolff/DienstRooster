using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Linq;
using System.Text;
using System.Text.Json.Serialization;
using System.Threading.Tasks;

namespace ServiceSchedule.Model
{
    internal class RoleMerged : Role, INotifyPropertyChanged
    {
        private List<Role>? _roles;
        public List<Role>? Roles {
            get
            {
                _roles = [.. GetRoles()];
                return _roles;
            }
        }
        IEnumerable<Role> GetRoles()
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
                            if (e.PropertyName == nameof(Modified) || e.PropertyName == nameof(IsFilled))
                            {
                                RaisePropertyChanged(e.PropertyName!);
                            }
                        };
                    }
                    yield return role;
                }
            }
        }

        public override bool Modified
        {
            get
            {
                return Roles?.Any(r => r.Modified)??false;
            }
            set
            {
            }
        }

        [JsonIgnore]
        public override bool IsFilled
        {
            get
            {
                return Roles?.All(r => r.IsFilled) ?? false;
            }        
        }

        public override Service Service { get; set; }
        public override List<Person> AllPersons { get; set; } = [];

        public override IEnumerable<Person> AvailablePersons => AllPersons;

        public override RoleDescription RoleDescription { get; set; }

        public event PropertyChangedEventHandler? PropertyChanged;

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
        public RoleMerged()
        {
            Service = Service.Default;
            RoleDescription = RoleDescription.Default;
        }
        private readonly static string[] superscript = ["¹", "²", "³", "", "*"];

        public override string ToString()
        {
            StringBuilder sb = new();
            List<Person> yielded = [];
            int count = 0;
            if (Roles != null)
            {
                foreach (var role in Roles)
                {
                    foreach (var person in role.GetPersons())
                    {
                        if (yielded.Contains(person))
                            continue;
                        sb.Append($"{person}");
                        sb.AppendLine(superscript[count]);
                        yielded.Add(person);
                    }
                    count++;
                }
            }

            return sb.ToString();
        }

        public override void RaisePropertyChanged(string propertyName)
        {
            PropertyChanged?.Invoke(this, new PropertyChangedEventArgs(propertyName));
        }
    }
}

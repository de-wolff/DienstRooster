using System.Diagnostics.CodeAnalysis;
using System.Text;

namespace ServiceSchedule.Model
{
    [method: SetsRequiredMembers]
    public class ServiceData()
    {
        #region Public Fields

        public static readonly string StartLine = "dienst:";

        #endregion Public Fields

        #region Internal Fields

        internal static readonly char[] separator = [',', ';'];

        #endregion Internal Fields

        #region Private Fields

        private List<Person> mPersons = [];
        private List<RoleDescription> mRoles = [];
        private List<Service> services = [];

        #endregion Private Fields

        #region Public Properties

        public List<Person> Persons
        {
            get
            {
                return mPersons;
            }
            set
            {
                mPersons = value;
            }
        }

        public List<RoleDescription> Roles
        {
            get
            {
                return mRoles;
            }
            set
            {
                mRoles = value;
            }
        }

        public List<Service> Services { get => services; set => services = value; }

        #endregion Public Properties

        #region Public Methods

        /// <summary>
        /// Updates each service in the <see cref="Services"/> collection by applying all role descriptions.
        /// </summary>
        /// <remarks>This method iterates through all services and applies each role description to them
        /// by invoking <c>FillService</c> on each role description.  After all role descriptions have been applied to a
        /// service, the <c>DateModified</c> and <c>CommentModified</c> properties of the service are set to <see
        /// langword="false"/>.</remarks>
        public void FillServices()
        {
            foreach (Service service in Services)
            {
                foreach (RoleDescription fb in mRoles)
                {
                    fb.FillService(service);
                }
                service.DateModified = false;
                service.CommentModified = false;
            }
        }

        #endregion Public Methods

        #region Internal Methods

        internal static Service CreateNormalService(DateTime dt, IEnumerable<RoleDescription> functieBeschrijvingen, IList<Person> persons)
        {
            Service service = new() { Date = dt + new TimeSpan(10, 0, 0) };
            List<Role> roles = [];
            foreach (var functiebeschrijving in functieBeschrijvingen)
            {
                Role? role = null;
                switch (functiebeschrijving.Type.ToLower())
                {
                    case "person":
                        var rp = new RolePerson() { RoleDescription = functiebeschrijving, Service = service };
                        rp.CalculatePersons(persons);
                        role = rp;
                        break;

                    case "persons":
                        var rpp = new RolePersons() { RoleDescription = functiebeschrijving, Service = service };
                        rpp.CalculatePersons(persons);
                        role = rpp;
                        break;

                    case "couple":
                        var rc = new RolePersonsWithCouple() { RoleDescription = functiebeschrijving, Service = service };
                        rc.CalculatePersons(persons);
                        role = rc;
                        break;

                    case "name":
                        role = new RoleName() { RoleDescription = functiebeschrijving, Service = service };
                        break;

                    case "binary":
                        role = new RoleBinary() { RoleDescription = functiebeschrijving, Service = service };
                        break;

                    default:
                        break;
                }
                if (role != null)
                    roles.Add(role);
            }
            service.Add(roles);
            return service;
        }
        internal void SendEmail(string period, Action<string, string, string> sendemail)
        {
            string salutation = Settings.Default.Salutation;
            string mailstart = Settings.Default.MailStart;
            string mailtail = Settings.Default.MailTail;
            string mailsubject = Settings.Default.MailSubject;
            // prepare output containers per person (only for those with abbreviations)
            Dictionary<string, SortedSet<DateTime>> persons = [];
            Dictionary<string, SortedSet<string>> roles = [];
            foreach (var person in mPersons)
            {
                var abbr = person.Abbreviation ?? string.Empty;
                persons[abbr] = [];
                roles[abbr] = [];
            }

            // build role -> services map to avoid scanning all services repeatedly
            var servicesByRole = new Dictionary<RoleDescription, List<Service>>();
            foreach (var d in Services)
            {
                foreach (var r in d.Roles)
                {
                    if (r?.RoleDescription == null) continue;
                    if (!servicesByRole.TryGetValue(r.RoleDescription, out var list))
                    {
                        list = [];
                        servicesByRole[r.RoleDescription] = list;
                    }
                    list.Add(d);
                }
            }

            foreach (RoleDescription fb in mRoles)
            {
                if (string.IsNullOrEmpty(fb.Sheet))
                {
                    if (!servicesByRole.TryGetValue(fb, out var relatedServices))
                        continue;
                    foreach (var p in fb.Persons)
                    {
                        var ab = p.Person.Abbreviation ?? string.Empty;
                        foreach (var d in relatedServices)
                        {
                            if (!roles.TryGetValue(ab, out var roleSet)) continue;
                            if (!roleSet.Contains(fb.Role))
                                roleSet.Add(fb.Role);
                            if (!persons[ab].Contains(d.Date))
                                persons[ab].Add(d.Date);
                        }
                    }
                }
            }
            foreach (var person in mPersons)
            {
                if (string.IsNullOrEmpty(person.Email) || string.IsNullOrEmpty(person.Abbreviation))
                    continue;
                if (persons[person.Abbreviation].Count == 0)
                    continue;
                StringBuilder sb = new();
                sb.AppendLine($"{salutation} {person.Name},");
                sb.AppendLine($"{mailstart}");
                sb.Append(string.Join(",", roles[person.Abbreviation]));
                sb.AppendLine();
                foreach (var date in persons[person.Abbreviation])
                {
                    sb.AppendLine($"{StartLine} {date:dd/MM/yy HH:mm},");
                }
                sb.AppendLine($"{mailtail}");

                sendemail(person.Email, $"{mailsubject} {period}-{person.Abbreviation}", sb.ToString());
            }
        }

        /// <summary>
        /// Updates user or general preferences based on the content of an email message.
        /// </summary>
        /// <param name="sender">The sender of the email message. Determines whether preferences are set for a specific user or applied
        /// generally.</param>
        /// <param name="body">The body content of the email message containing preference information to be processed.</param>
        internal void SetPreferencesFromMail(string sender, string body)
        {
            if (TryGetPerson(sender, out Person? person))
            {
                HandlePreferencesFromMail(body, (a, b) => HandlePersonMailRequest(person, a, b));
            }
            else
            {
                HandlePreferencesFromMail(body, (a, b) => HandleGeneralMailRequest(a, b, sender));
            }
        }

        /// <summary>
        /// Attempts to retrieve a <see cref="Person"/> object that matches the specified abbreviation.
        /// </summary>
        /// <param name="abbreviation">The abbreviation to search for. Cannot be <see langword="null"/>.</param>
        /// <param name="person">— When this method returns, contains the <see cref="Person"/> associated with the specified abbreviation, if
        /// found; otherwise, <see langword="null"/>.</param>
        /// <returns><see langword="true"/> if a <see cref="Person"/> with the specified abbreviation is found; otherwise, <see
        /// langword="false"/>.</returns>
        internal bool TryGetPerson(string abbreviation, [NotNullWhen(true)] out Person? person)
        {
            person = Persons.FirstOrDefault(p => abbreviation.Equals(p.Abbreviation));
            return person != null;
        }

        #endregion Internal Methods

        #region Private Methods

        private static void HandlePreferencesFromMail(string body, Action<DateTime, string> action)
        {
            string[] lines = body.Split(separator, StringSplitOptions.RemoveEmptyEntries);
            foreach (var line in lines)
            {
                if (line.Contains(StartLine))
                {
                    string[] parts = line[(line.IndexOf(StartLine) + StartLine.Length)..].
                        Split(',', StringSplitOptions.RemoveEmptyEntries);
                    if (parts.Length >= 2)
                    {
                        if (DateTime.TryParse(parts[0], out DateTime dt))
                        {
                            action(dt, parts[1].Trim());
                        }
                    }
                }
            }
        }

        /// <summary>
        ///
        /// </summary>
        /// <param name="dt"></param>
        /// <param name="name"></param>
        /// <param name="abbreviation"></param>
        private void HandleGeneralMailRequest(DateTime dt, string name, string abbreviation)
        {
            if (name.Length == 0)
                return;
            foreach (var service in services)
            {
                if (service.Date.Date == dt.Date)
                {
                    foreach (var role in service.Roles)
                        if (!role.IsFilled)
                        {
                            if (role is RolePerson p)
                            {
                                if (p.RoleDescription.Role.Equals(abbreviation))
                                {
                                    if (TryGetPerson(name, out Person? person))
                                    {
                                        p.Person = person;
                                    }
                                }
                            }
                            else if (role is RoleName n)
                            {
                                if (n.RoleDescription.Role.Equals(abbreviation))
                                {
                                    n.Name = name;
                                }
                            }
                        }
                }
            }
        }
        /// <summary>
        /// Processes a mail request for a person by updating their service preferences or exclusions based on the
        /// specified action and date.
        /// </summary>
        /// <remarks>If no matching person is found for the given abbreviation, or if no service matches
        /// the specified date, the method performs no action. Only the first matching service is affected.</remarks>
        /// <param name="person">The person for whom the mail request is being processed. </param>
        /// <param name="dt">The date of the service for which the mail request is being handled. Only services matching this date are
        /// considered.</param>
        /// <param name="action">The action to perform for the person. If the first character (case-insensitive) is 'v', the person is set as
        /// a preferred participant for the service; otherwise, the person is excluded from the service. If the string
        /// is empty, no action is taken.</param>
        private void HandlePersonMailRequest(Person? person, DateTime dt, string action)
        {
            if (person != null)
            {
                foreach (var service in services)
                {
                    if (service.Date.Date == dt.Date)
                    {
                        if (action.Length != 0)
                        {
                            if (action.ToLower()[0] == 'v')
                                service.SetPreference(person);
                            else
                                service.Exclude(person);
                            return;
                        }
                    }
                }
            }
        }

        #endregion Private Methods
    }
}
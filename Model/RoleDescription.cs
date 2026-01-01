namespace ServiceSchedule.Model
{
    /// <summary>
    /// Represents the description and configuration of a role within a service, including assignment rules,
    /// constraints, and associated persons.
    /// </summary>
    /// <remarks><para> <see cref="RoleDescription"/> encapsulates metadata and assignment logic for a role,
    /// such as its name, necessity, visibility, and assignment conditions. It also maintains collections of related
    /// roles and persons, supporting complex assignment scenarios and constraints. </para> <para> Instances of this
    /// class are typically used to define the structure and requirements for roles in scheduling or service allocation
    /// systems. The properties allow for specifying dependencies, exclusions, and assignment preferences.
    /// </para></remarks>
    public class RoleDescription
    {
        public static RoleDescription Default { get; } = new RoleDescription() { Role = "Default" };
        // Name of the role.
        public string Role { get; init; }

        // Contact email for this role.
        public string? Email { get; init; }

        // Indicates whether this role is mandatory for the service.
        public bool Necessary { get; init; } = false;

        // Indicates whether this role should be hidden in the user interface.
        public bool Hide { get; init; } = false;

        // Number of persons required for this role.
        public int Number { get; set; } = 1;

        // Type of the role, defaulting to "Person".
        public string Type { get; set; } = "Person";

        // Specifies a sheet name with prefilled values if applicable.
        public string? Sheet { get; init; }

        // Condition under which this role should be assigned. typical a role name of a binary role
        public string? OnlyIf { get; init; }

        // List of roles that can not be assigned together with this role.
        public List<RoleDescription> Exclude { get; set; } = new List<RoleDescription>();

        // List of persons capable for this role description.
        public List<PersonDescription> Persons { get; set; } = new List<PersonDescription>();

        public string? Comment { get; set; }

        public RoleDescription()
        { 
            Role = "Default";
        }

        /// <summary>
        /// Attempts to fill the specified service role with one or more persons based on the current role and
        /// assignment criteria.
        /// </summary>
        /// <remarks>This method selects the role within the provided service that matches the current
        /// <see cref="Role"/> and attempts to assign suitable persons to it. The assignment logic depends on the type
        /// of role (single or multiple persons) and may update the state of the role and associated persons
        /// accordingly. If the role is already filled, no changes are made. The method also updates the <c>Modified</c>
        /// property of the affected role to reflect whether it was changed.</remarks>
        /// <param name="service">The <see cref="Service"/> instance whose roles are to be filled. Must not be <c>null</c>.</param>
        public void FillService(Service service)
        {
            if (Role != null && service.Roles.Any(r => r.RoleDescription.Role == Role))
            {
                var role = service.Roles.Where(r => r.RoleDescription.Role == Role).First();
                if (role != null)
                {
                    if (!role.IsFilled)
                    {
                        if (role is RolePerson roleP)
                        {
                            PersonDescription? person = PreferredExclusive(service, roleP, null);
                            if (person != null)
                            {
                                // person.Number++; will be done in setter
                                roleP.Person = person.Person;
                            }
                        }
                        else if (role is RolePersons rolePP)
                        {
                            do
                            {
                                PersonDescription? person = PreferredExclusive(service, rolePP, rolePP.Persons);
                                if (person == null)
                                    break;
                                person.Number++;
                                rolePP.Persons.Add(person.Person);
                            }
                            while (rolePP.Persons.Count < Number);
                        }
                        else if (role is RolePersonsWithCouple roleC)
                        {
                            do
                            {
                                bool druk = false;
                                if (service.Roles.Any(f => f is RoleBinary)) { druk = true; }
                                if (roleC.Persons.Count > 1) { druk = false; }

                                PersonDescription? person = PreferredExclusive(service, roleC, druk);
                                if (person == null)
                                    break;
                                person.Number++;
                                roleC.Persons.Add(person.Person);
                            }
                            while (roleC.Persons.Count < Number);
                        }
                    }
                    role.Modified = !role.IsFilled;
                }
            }
        }

        /// <summary>
        /// Retrieves the <see cref="PersonDescription"/> associated with the specified <paramref name="person"/>.
        /// </summary>
        /// <param name="person">The person for whom to retrieve the description. Must not be null.</param>
        /// <returns>The <see cref="PersonDescription"/> for the specified person, or <see langword="null"/> if no matching
        /// description is found.</returns>
        internal PersonDescription? GetPersonDescription(Person person)
        {
            return Persons.Where(p => p.Person == person).FirstOrDefault();
        }

        private bool IsPreferred(Service service, Person person, Role role)
        {
            var p = GetPersonDescription(person);
            if (p == null)
                return false;
            if (service.ZondagNr != 0 && p.Sunday == service.ZondagNr)
            {
                return true;
            }

            if (service.Roles.OfType<RolePerson>().Any(f => person.IsCompanionOrSelf(f?.Person)))
            {
                return true;
            }
            if ((role is RolePersons || p.NoCount) && service.Roles.OfType<RolePersons>().Any(
                f => f.Persons.Any(pp => p.Person.IsCompanionOrSelf(pp))))
            {
                return true;
            }
            if (service.Roles.OfType<RolePersonsWithCouple>().Any(
                f => f.Persons.Any(pp => p.Person.IsCompanionOrSelf(pp))))
            {
                return true;
            }
            return false;
        }

        /// <summary>
        /// Selects the most suitable <see cref="PersonDescription"/> for a given role and service, excluding specified
        /// persons and considering availability and workload.
        /// </summary>
        /// <remarks>The selection process considers several factors, including exclusion list, current
        /// workload, role compatibility, and special conditions such as spare status or prior assignments. If no
        /// preferred candidate is found, the method may return a spare person or <see langword="null"/> if none are
        /// available.</remarks>
        /// <param name="service">The service context for which a person is being selected.</param>
        /// <param name="role">The role that needs to be filled.</param>
        /// <param name="Exclude">A collection of persons to exclude from consideration. Can be <see langword="null"/> to include all
        /// available persons.</param>
        /// <returns>The preferred <see cref="PersonDescription"/> that matches the selection criteria; or <see langword="null"/>
        /// if no suitable person is found.</returns>
        private PersonDescription? PreferredExclusive(Service service, Role role, IEnumerable<Person>? Exclude)
        {
            int min = int.MaxValue;
            int max = int.MinValue;
            var available = role.AvailablePersons.ToList();
            /// First pass to determine min and max
            foreach (var person in available)
            {
                var p = GetPersonDescription(person);
                if (p == null) continue;
                if (Exclude != null && Exclude.Contains(person)) continue;
                if (p.Spare || p.NoCount)
                    continue;
                min = min > p.Number ? p.Number : min;
                max = max < p.Number ? p.Number : max;
            }
            /// Second pass to find preferred person
            foreach (var person in available)
            {
                if (Exclude != null && Exclude.Contains(person)) continue;
                if (IsPreferred(service, person, role))
                {
                    var p = GetPersonDescription(person)!;

                    if (p.Number < min + 2 || p.NoCount)
                        return p;
                }
            }
            /// Third pass: if no preferred find person with min count
            foreach (var person in available)
            {
                if (Exclude != null && Exclude.Contains(person)) continue;
                var p = GetPersonDescription(person);
                if (p == null || p.Sunday != null)
                    continue;
                if (p.Number == min && !p.Spare)
                {
                    return p;
                }
            }
            /// Fourth pass if no one avaliable find spare person
            foreach (var person in available)
            {
                if (Exclude != null && Exclude.Contains(person)) continue;
                var p = GetPersonDescription(person);
                if (p == null || p.Sunday != null)
                    continue;
                if (p.Spare)
                {
                    return p;
                }
            }
            return null;
        }

        /// <summary>
        /// Selects the most suitable <see cref="PersonDescription"/> for a given role and service, excluding specified
        /// persons and considering availability and workload.
        /// </summary>
        /// <remarks>The selection process considers several factors, including exclusion list, current
        /// workload, role compatibility, and special conditions such as spare status or prior assignments. If no
        /// preferred candidate is found, the method may return a spare person or <see langword="null"/> if none are
        /// available.</remarks>
        /// <param name="service">The service context for which a person is being selected.</param>
        /// <param name="role">The role that needs to be filled.</param>
        /// <param name="busy"><see langword="true"/> to prioritize selection among persons who can handle more stressfull situations; otherwise, selects from
        /// all available persons.</param>
        /// <returns>The preferred <see cref="PersonDescription"/> that matches the selection criteria; or <see langword="null"/>
        /// if no suitable person is found.</returns>
        private PersonDescription? PreferredExclusive(Service service, RolePersonsWithCouple role, bool busy)
        {
            int min = int.MaxValue;
            int max = int.MinValue;
            int stressmin = int.MaxValue;
            int stressmax = int.MinValue;
            var available = role.AvailablePersons.ToList();
            /// Determine if we need to select a companion, or a single person
            /// The first two items must be a couple, further items single persons
            bool mustbecompanion = role.Persons.Count < 2;
            /// First pass to determine min and max
            foreach (var person in available)
            {
                var p = GetPersonDescription(person);
                if (p == null) continue;
                if (role.Persons.Contains(person)) continue;
                if (p.Spare || p.NoCount)
                    continue;
                //todo: check if companion is also available
                if (mustbecompanion && person.Companion == null) continue;
                if (!mustbecompanion && person.Companion != null) continue;
                if (p.Busy)
                {
                    stressmin = stressmin > p.Number ? p.Number : stressmin;
                    stressmax = stressmax < p.Number ? p.Number : stressmax;
                }
                min = min > p.Number ? p.Number : min;
                max = max < p.Number ? p.Number : max;
            }
            /// Second pass to find preferred person for stressfull services
            if (busy)
            {
                foreach (var person in available)
                {
                    if (role.Persons.Contains(person)) continue;
                    var p = GetPersonDescription(person);
                    if (p == null)
                        continue;

                    if (p.Busy)
                    {
                        if (p.Number == stressmin && !p.Spare)
                        {
                            return p;
                        }
                    }
                }
            }
            /// Third pass to find preferred person
            foreach (var person in available)
            {
                if (role.Persons.Contains(person)) continue;
                if (IsPreferred(service, person, role))
                {
                    var p = GetPersonDescription(person)!;

                    if (p.Number < min + 2 || p.NoCount)
                        return p;
                }
            }
            /// Fourth pass: if no preferred find person with min count
            foreach (var person in available)
            {
                if (role.Persons.Contains(person)) continue;
                //todo: check if companion is also available
                if (mustbecompanion && person.Companion == null) continue;
                if (!mustbecompanion && person.Companion != null) continue;
                var p = GetPersonDescription(person);
                if (p == null || p.Sunday != null)
                    continue;
                if (p.Number == min && !p.Spare)
                {
                    return p;
                }
            }
            /// Fifth pass if no one avaliable find spare person
            foreach (var person in available)
            {
                if (role.Persons.Contains(person)) continue;
                var p = GetPersonDescription(person);
                if (p == null || p.Sunday != null)
                    continue;
                if (p != null && p.Spare)
                {
                    return p;
                }
            }
            return null;
        }

        public Type GetRoleType()
        {
            switch (this.Type.ToLower())
            {
                case "name":
                    return typeof(RoleName);

                case "person":
                    return typeof(RolePerson);

                case "persons":
                    return typeof(RolePersons);

                case "couple":
                    return  typeof(RolePersonsWithCouple);

                case "binary":
                    return typeof(RoleBinary);
                default:
                    return typeof(RolePerson);
            }
        }
        public override string ToString()
        {
            return Role;
        }
    }
}
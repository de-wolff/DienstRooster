namespace ServiceSchedule.Model
{
    public class ServiceRole
    {
        #region Private Fields

        private bool active;

        #endregion Private Fields

        #region Public Properties

        public bool Active
        {
            get => active;
            set
            {
                active = value;
                if (Service != null && Description != null)
                {
                    if (active)
                    {
                        if (!Service.Roles.Any(r => r.RoleDescription == Description))
                        {
                            Role? newRole = null;
                            switch (Description.Type.ToLower())
                            {
                                case "person":
                                    var rp = new RolePerson() { RoleDescription = Description, Service = Service };
                                    rp.CalculatePersons(Description.Persons.Select(p => p.Person));
                                    newRole = rp;
                                    break;

                                case "persons":
                                    var rpp = new RolePersons() { RoleDescription = Description, Service = Service };
                                    rpp.CalculatePersons(Description.Persons.Select(p => p.Person));
                                    newRole = rpp;
                                    break;

                                case "couple":
                                    var rpc = new RolePersonsWithCouple() { RoleDescription = Description, Service = Service };
                                    rpc.CalculatePersons(Description.Persons.Select(p => p.Person));
                                    newRole = rpc;
                                    break;

                                case "binary":
                                    var rb = new RoleBinary() { RoleDescription = Description, Value = true, Service = Service };
                                    newRole = rb;
                                    break;
                            }
                            if (newRole != null)
                            {
                                Service.Roles.Add(newRole);
                                Service.Modified = true;
                            }
                        }
                    }
                    else
                    {
                        var roleToRemove = Service.Roles.FirstOrDefault(r => r.RoleDescription == Description);
                        if (roleToRemove != null)
                        {
                            Service.Roles.Remove(roleToRemove);
                            Service.Modified = true;
                        }
                    }
                }
            }
        }

        public RoleDescription? Description { get; init; }
        public string Name => Description?.Role ?? string.Empty;
        public Role? Role { get; set; }
        public Service? Service { get; init; }

        #endregion Public Properties
    }
}
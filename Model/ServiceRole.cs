namespace ServiceSchedule.Model
{
    public class ServiceRole
    {
        private bool active;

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

        public Role? Role { get; set; }
        public string Name => Description?.Role ?? string.Empty;
        public Service? Service { get; init; }
        public RoleDescription? Description { get; init; }
    }
}
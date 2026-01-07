using ServiceSchedule.Excel;
using ServiceSchedule.Model;
using System.Collections.Concurrent;
using System.Diagnostics;

namespace ServiceSchedule.ImExport
{
    internal static class ExcelReader
    {
        #region Internal Fields

        internal static readonly char[] separator = [',', ';'];

        #endregion Internal Fields

        #region Private Fields

        private static readonly string ExcelDateColumn = Settings.Default.ExcelDateColumn;
        private static readonly string ExcelStartDateCell = Settings.Default.ExcelStartDateCell;
        private static readonly string ExcelValueColumn = Settings.Default.ExcelValueColumn;
        private static readonly TimeSpan NormalServiceTime = Settings.Default.NormalServiceTime;

        #endregion Private Fields

        #region Internal Methods

        internal static ServiceData? CreateFromExcel(this Workbook wb, uint jaar, uint kwartaal)
        {
            DateTime startDate = new((int)jaar, (int)((kwartaal - 1) * 3 + 1), 1);
            DateTime endDate = startDate.AddMonths(3).AddDays(-1);
            List<RoleDescription> jobdescriptions = wb.ReadRoles();
            List<Person> persons = wb.ReadPersons(jobdescriptions);
            List<Service> services = wb.ReadServices(jobdescriptions, persons, startDate, endDate);
            return new ServiceData() { Services = services, Persons = persons, Roles = jobdescriptions };
        }

        internal static ServiceData? UpdateFromExcel(this Workbook wb, ServiceData serviceData, uint jaar, uint kwartaal)
        {
            DateTime startDate = new((int)jaar, (int)((kwartaal - 1) * 3 + 1), 1);
            DateTime endDate = startDate.AddMonths(3).AddDays(-1);
            List<RoleDescription> roledescriptions = wb.ReadRoles();
            List<Person> persons = wb.ReadPersons(roledescriptions);
            foreach (var p in persons)
            {
                var existingPerson = serviceData.Persons.Where(per => per.Abbreviation.Equals(p.Abbreviation)).FirstOrDefault();
                if (existingPerson == null)
                {
                    // Add new person
                    serviceData.Persons.Add(p);
                }
                else
                {
                    // Update existing person
                    existingPerson.Assign(p);
                }
            }
            foreach (var rd in roledescriptions)
            {
                var existingRd = serviceData.Roles.Where(r => r.Role.Equals(rd.Role)).FirstOrDefault();
                if (existingRd != null)
                {
                    // Update existing role description
                    existingRd.Assign(rd, serviceData.Persons, serviceData.Roles);
                }
                else
                {
                    int index = roledescriptions.IndexOf(rd);
                    rd.UpdatePersons(serviceData.Persons);
                    rd.UpdateRoles(serviceData.Roles);
                    // Add new role description
                    Debug.WriteLine($"Role {rd.Role} added");

                    serviceData.Roles.Insert(index, rd);
                }
            }

            List<Service> services = wb.ReadServices(roledescriptions, persons, startDate, endDate);
            foreach (var service in services)
            {
                var existingService = serviceData.Services.Where(s => s.Date.Date == service.Date.Date).FirstOrDefault();
                if (existingService != null)
                {
                    List<Role> oldRoles = [.. existingService.Roles];
                    existingService.Roles.Clear();
                    foreach (var role in service.Roles)
                    {
                        var existingRole = oldRoles.Where(r => r.RoleDescription.Role == role.RoleDescription.Role).FirstOrDefault();
                        if (existingRole != null)
                        {
                            if (existingRole.RoleDescription.AddedPersons.Count > 0)
                                existingRole.AllPersons.AddRange(existingRole.RoleDescription.AddedPersons.Select(p => p.Person));
                            if (existingRole.GetType() != role.GetType())
                            {
                                // Replace role with new type
                                List<Person> allPersons = [.. existingRole.AllPersons];
                                existingService.Roles.Remove(existingRole);
                                existingRole.RoleDescription.Comment = role.RoleDescription.Comment;
                                existingRole.RoleDescription.Email = role.RoleDescription.Email;
                                existingRole.RoleDescription.Hide = role.RoleDescription.Hide;
                                existingRole.RoleDescription.Necessary = role.RoleDescription.Necessary;
                                existingRole.RoleDescription.Number = role.RoleDescription.Number;
                                existingRole.RoleDescription.OnlyIf = role.RoleDescription.OnlyIf;
                                existingRole.RoleDescription.Type = role.RoleDescription.Type;
                                role.RoleDescription = existingRole.RoleDescription;
                                role.AllPersons.Clear();
                                role.AllPersons.AddRange(allPersons);
                                existingRole.RoleDescription = serviceData.Roles.Where(r => r.Role == existingRole.RoleDescription.Role).First();

                                /*
                                role.AllPersons.Clear();
                                role.AllPersons.AddRange(existingRole.AllPersons);
                                role.RoleDescription.Persons.Clear();
                                foreach (PersonDescription p in existingRole.RoleDescription.Persons)
                                {
                                    role.RoleDescription.Persons.Add(p);
                                }
                                role.RoleDescription.Exclude.Clear();
                                foreach (RoleDescription r in existingRole.RoleDescription.Exclude)
                                {
                                    role.RoleDescription.Exclude.Add(r);
                                }
                                */
                                if (role is RolePerson erp)
                                {
                                    erp.Person = existingRole.GetPersons().FirstOrDefault();
                                }
                                else if (role is RolePersons erpp)
                                {
                                    erpp.Persons.Clear();
                                    erpp.Persons.AddRange(existingRole.GetPersons());
                                }
                                else if (role is RolePersonsWithCouple erpc)
                                {
                                    erpc.Persons.Clear();
                                    erpc.Persons.AddRange(existingRole.GetPersons());
                                }
                                role.Service = existingService;
                                existingService.Roles.Add(role);
                            }
                            else
                            {
                                existingRole.RoleDescription = serviceData.Roles.Where(r => r.Role == existingRole.RoleDescription.Role).First();
                                existingRole.Service = existingService;
                                existingService.Roles.Add(existingRole);
                            }
                        }
                        else
                        {
                            int index = service.Roles.IndexOf(role);
                            // Add new role
                            role.Service = existingService;
                            role.UpdatePersons(serviceData.Persons);

                            existingService.Roles.Insert(index, role);
                            Debug.WriteLine($"Role {role.RoleDescription.Role} added for service {existingService}");
                        }

                        /*
                        else
                            existingRole.Assign(role, serviceData.Persons);*/
                    }
                }
                else
                {
                    // Add new service
                    //                    serviceData.Services.Add(service);
                    Debug.WriteLine($"Service not added for {service.Date.Date}");
                }
            }
            return serviceData;
        }

        #endregion Internal Methods

        #region Private Methods

        private static List<Person> ReadPersons(this Workbook wb, List<RoleDescription> roledescriptions)
        {
            List<Person> persons = [];
            using Worksheet? ws_personen = wb?.GetWorkSheet(Settings.Default.ExcelSheetPersons);
            if (ws_personen != null)
            {
                ws_personen.ReadHeaders();

                int rowIndex = 2;
                do
                {
                    Row? row = ws_personen.GetRow(rowIndex);
                    if (row == null || row.GetString("surname") == null)
                        break;
                    Person persoon = new()
                    {
                        Surname = row.GetString("surname") ?? "",
                        Abbreviation = row.GetString("abbreviation") ?? "",
                        Title = row.GetString("title"),
                        Prefix = row.GetString("prefix"),
                        Phone = row.GetString("phone"),
                        Email = row.GetString("email"),
                    };

                    persons.Add(persoon);

                    for (int i = 0; i < roledescriptions.Count; i++)
                    {
                        string? val = row.GetString(roledescriptions[i].Role);
                        if (!string.IsNullOrEmpty(val))
                        {
                            bool spare = false;
                            bool busy = false;
                            bool nocount = false;
                            val = val.Trim();
                            if (!int.TryParse(val, out int sunday))
                                sunday = 0;
                            char first = char.ToLowerInvariant(val[0]);
                            switch (first)
                            {
                                case 'n':
                                    nocount = true;
                                    break;

                                case 's':
                                    spare = true;
                                    break;

                                case 'b':
                                    busy = true;
                                    break;
                            }
                            roledescriptions[i].Persons.Add(new PersonDescription
                            {
                                Person = persoon,
                                Spare = spare,
                                NoCount = nocount,
                                Busy = busy,
                                Number = 0,
                                Sunday = sunday == 0 ? null : sunday
                            });
                        }
                    }
                    rowIndex++;
                } while (true);
                // build abbreviation -> person map for fast lookup
                var personByAbbrev = new Dictionary<string, Person>(StringComparer.OrdinalIgnoreCase);
                foreach (var p in persons)
                {
                    if (!string.IsNullOrEmpty(p.Abbreviation) && !personByAbbrev.ContainsKey(p.Abbreviation))
                        personByAbbrev[p.Abbreviation] = p;
                }

                rowIndex = 2;
                do
                {
                    Row? row = ws_personen.GetRow(rowIndex);
                    if (row == null || row.GetString("surname") == null)
                        break;
                    string? companion = row.GetString("companion");
                    if (!string.IsNullOrEmpty(companion) && personByAbbrev.ContainsKey(companion))
                    {
                        string? abbreviation = row.GetString("abbreviation");
                        if (!string.IsNullOrEmpty(abbreviation) && personByAbbrev.TryGetValue(abbreviation, out Person? person))
                        {
                            if (person != null && personByAbbrev.TryGetValue(companion, out Person? comp))
                                person.Companion = comp;
                        }
                    }
                    rowIndex++;
                } while (true);
            }
            return persons;
        }

        private static List<RoleDescription> ReadRoles(this Workbook wb)
        {
            List<RoleDescription> roledescriptions = [];
            using Worksheet? ws_roles = wb?.GetWorkSheet(Settings.Default.ExcelSheetRoles);
            if (ws_roles != null)
            {
                ws_roles.ReadHeaders();
                int rowIndex = 2;
                do
                {
                    Row? row = ws_roles.GetRow(rowIndex);
                    if (row == null || row.GetString("role") == null)
                        break;
                    RoleDescription description = new()
                    {
                        Comment = row.GetString("comment"),
                        Description = row.GetString("description"),
                        Email = row.GetString("email"),
                        Hide = row.GetBool("hide"),
                        Necessary = row.GetBool("necessary"),
                        Number = int.TryParse(row.GetString("number"), out int a) ? a :1,
                        OnlyIf = row.GetString("only on"),
                        Role = row.GetString("role") ?? "",
                        Sheet = row.GetString("sheet"),
                        Type = row.GetString("type") ?? "Person",
                    };
                    roledescriptions.Insert(0, description);
                    rowIndex++;
                } while (true);

                // Build dictionary for fast lookup when processing excludes and merges
                var roleMap = new Dictionary<string, RoleDescription>(StringComparer.OrdinalIgnoreCase);
                foreach (var rd in roledescriptions)
                {
                    if (!string.IsNullOrWhiteSpace(rd.Role) && !roleMap.ContainsKey(rd.Role.Trim()))
                        roleMap[rd.Role.Trim()] = rd;
                }

                rowIndex = 2;
                do
                {
                    Row? row = ws_roles.GetRow(rowIndex);
                    if (row == null || row.GetString("role") == null)
                        break;
                    string[]? exclude = row.GetString("exclude")?.Split(",");
                    string[]? merge = row.GetString("merge")?.Split(",");
                    if (exclude != null)
                    {
                        var roleKey = row.GetString("role")?.Trim();
                        if (roleKey == null) { rowIndex++; continue; }
                        if (!roleMap.TryGetValue(roleKey, out RoleDescription? description)) { rowIndex++; continue; }
                        foreach (string role in exclude)
                        {
                            var rk = role.Trim();
                            if (roleMap.TryGetValue(rk, out RoleDescription? excludeRole))
                            {
                                description.Exclude.Add(excludeRole);
                            }
                        }
                    }
                    if (merge != null)
                    {
                        var roleKey = row.GetString("role")?.Trim();
                        if (roleKey == null) { rowIndex++; continue; }
                        if (!roleMap.TryGetValue(roleKey, out RoleDescription? description)) { rowIndex++; continue; }
                        foreach (string role in merge)
                        {
                            var rk = role.Trim();
                            if (roleMap.TryGetValue(rk, out RoleDescription? excludeRole))
                            {
                                description.Merge.Add(excludeRole);
                            }
                        }
                    }
                    rowIndex++;
                } while (true);
            }
            return roledescriptions;
        }
        private static List<Service> ReadServices(this Workbook wb, List<RoleDescription> roledescriptions, List<Person> persons,
                DateTime startDate, DateTime endDate
            )
        {
            List<Service> services = [];
            List<ServiceDescription> ServiceDescriptions = [];
            using Worksheet? ws_diensten = wb.GetWorkSheet(Settings.Default.ExcelSheetServices);
            if (ws_diensten != null)
            {
                ws_diensten.ReadHeaders();
                try
                {
                    ws_diensten.SetCellDate(ExcelStartDateCell, startDate);
                }
                catch { }
                int row = 2;
                do
                {
                    if (ws_diensten.GetRow(row) is Row er)
                    {
                        DateTime? dt = er.GetDate(Settings.Default.ExcelDateColumn);
                        if (dt != null)
                        {
                            if (dt < startDate)
                            {
                                row++;
                            }
                            else
                            {
                                break;
                            }
                        }
                        else
                        {
                            break;
                        }
                    }
                    else
                    {
                        break;
                    }
                } while (true);
                for (DateTime dt = startDate; dt <= endDate; dt = dt.AddDays(1))
                {
                    if (ws_diensten.GetRow(row) is Row er)
                    {
                        DateTime? rowdate = er.GetDate(ExcelDateColumn);
                        if (rowdate != dt)
                        {
                            if (dt.DayOfWeek == DayOfWeek.Sunday)
                            {
                                ServiceDescriptions.Add(new ServiceDescription() { Date = dt + NormalServiceTime });
                            }
                        }
                        else
                        {
                            bool onlyNecessary = er.GetBool("only necessary");
                            DateTime? time = er.GetDate("time");
                            if (time != null)
                            {
                                ServiceDescriptions.Add(new ServiceDescription() { Date = dt + time.Value.TimeOfDay, OnlyRequired = onlyNecessary, Comment = er.GetString("comment") });
                            }
                            else
                            {
                                ServiceDescriptions.Add(new ServiceDescription() { Date = dt + NormalServiceTime, Comment = er.GetString("comment") });
                            }
                            row++;
                        }
                    }
                    else
                    {
                        break;
                    }
                }
            }

            // Create a person abbreviation map for O(1) lookups
            var personByAbbrev = new Dictionary<string, Person>(StringComparer.OrdinalIgnoreCase);
            foreach (var p in persons)
            {
                if (!string.IsNullOrEmpty(p.Abbreviation) && !personByAbbrev.ContainsKey(p.Abbreviation))
                    personByAbbrev[p.Abbreviation] = p;
            }

            var concurrentServices = new ConcurrentBag<Service>();
            Parallel.ForEach(ServiceDescriptions, description =>
            {
                List<Role> localRoles = [];

                var service = new Service() { Date = description.Date, Comment = description.Comment };
                foreach (var roledescription in roledescriptions)
                {
                    if (description.OnlyRequired && !roledescription.Necessary)
                        continue;
                    if (!string.IsNullOrEmpty(roledescription.Sheet))
                        continue;
                    //                    if (!string.IsNullOrEmpty(jobdescription.OnlyIf) && !presentRoleNames.Contains(jobdescription.OnlyIf))
                    //                    continue;

                    Role? role = null;
                    var typeLower = roledescription.Type?.ToLowerInvariant() ?? "person";
                    switch (typeLower)
                    {
                        case "person":
                            var rp = new RolePerson() { RoleDescription = roledescription, Service = service };
                            rp.CalculatePersons(persons);
                            role = rp;
                            break;

                        case "persons":
                            var rpp = new RolePersons() { RoleDescription = roledescription, Service = service };
                            rpp.CalculatePersons(persons);
                            role = rpp;
                            break;

                        case "couple":
                            var rc = new RolePersonsWithCouple() { RoleDescription = roledescription, Service = service };
                            rc.CalculatePersons(persons);
                            role = rc;
                            break;

                        case "merged":
                            role = new RoleMerged() { RoleDescription = roledescription, Service = service };
                            break;

                        case "name":
                            role = new RoleName() { RoleDescription = roledescription, Service = service };
                            break;

                        case "binary":
                            role = new RoleBinary() { RoleDescription = roledescription, Service = service };
                            break;

                        default:
                            break;
                    }

                    if (role != null)
                    {
                        localRoles.Add(role);
                    }
                }
                service.Add(localRoles);
                concurrentServices.Add(service);
            });
            var serviceByDate = new Dictionary<DateTime, Service>();
            foreach (var s in concurrentServices.OrderBy(s => s.Date))
            {
                serviceByDate[s.Date.Date] = s;
                services.Add(s);
            }

            foreach (var jobdescription in roledescriptions)
            {
                if (!string.IsNullOrEmpty(jobdescription.Sheet))
                {
                    using Worksheet? ws_functie = wb?.GetWorkSheet(jobdescription.Sheet);
                    if (ws_functie != null)
                    {
                        ws_functie.ReadHeaders();
                        int rowIndex = 2;
                        do
                        {
                            Row? row = ws_functie.GetRow(rowIndex);
                            if (row == null || row.GetDate(ExcelDateColumn) == null)
                                break;
                            var rowDateVal = row.GetDate(ExcelDateColumn);
                            if (rowDateVal.HasValue && serviceByDate.TryGetValue(rowDateVal.Value.Date, out var service))
                            {
                                var typeLower = jobdescription.Type?.ToLowerInvariant() ?? "person";
                                switch (typeLower)
                                {
                                    case "person":
                                        var abbrev = row.GetString(ExcelValueColumn);
                                        if (abbrev != null && personByAbbrev.TryGetValue(abbrev.Trim(), out var p))
                                        {
                                            var functie = new RolePerson() { RoleDescription = jobdescription, Person = p, Service = service };
                                            functie.CalculatePersons(persons);
                                            service.Roles.Add(functie);
                                        }
                                        break;

                                    case "persons":
                                        var pp = row.GetString(ExcelValueColumn);
                                        if (pp != null)
                                        {
                                            var fnpp = new RolePersons() { RoleDescription = jobdescription, Service = service };
                                            var pl = pp.Split(separator).Select(a => a.Trim()).ToList();
                                            foreach (var prs in pl)
                                            {
                                                if (personByAbbrev.TryGetValue(prs, out var persoon))
                                                {
                                                    fnpp.Persons.Add(persoon);
                                                }
                                            }
                                            fnpp.CalculatePersons(persons);

                                            service.Roles.Add(fnpp);
                                        }
                                        break;

                                    case "couple":
                                        var cc = row.GetString(ExcelValueColumn);
                                        if (cc != null)
                                        {
                                            var fnpp = new RolePersonsWithCouple() { RoleDescription = jobdescription, Service = service };
                                            var pl = cc.Split(separator).Select(a => a.Trim()).ToList();
                                            foreach (var prs in pl)
                                            {
                                                if (personByAbbrev.TryGetValue(prs, out var persoon))
                                                {
                                                    fnpp.Persons.Add(persoon);
                                                }
                                            }
                                            fnpp.CalculatePersons(persons);

                                            service.Roles.Add(fnpp);
                                        }
                                        break;

                                    case "name":
                                        service.Roles.Add(new RoleName() { RoleDescription = jobdescription, Name = row.GetString(ExcelValueColumn), Service = service });
                                        break;

                                    case "binary":
                                        var waarde = row.GetString(ExcelValueColumn);
                                        if (!string.IsNullOrWhiteSpace(waarde))
                                            service.Roles.Add(new RoleBinary() { RoleDescription = jobdescription, Value = true, Service = service });
                                        break;
                                }
                            }
                            { rowIndex++; }
                        } while (true);
                    }
                }
            }
            foreach (var jobdescription in roledescriptions)
            {
                if (!string.IsNullOrEmpty(jobdescription.OnlyIf))
                {
                    foreach (var service in services)
                    {
                        var rule = service.Roles.Where(r => r.RoleDescription.Role.Equals(jobdescription.OnlyIf!)).FirstOrDefault();
                        {
                            if (rule == null)
                            {
                                var toRemove = service.Roles.Where(r => r.RoleDescription == jobdescription).FirstOrDefault();
                                if (toRemove != null)
                                {
                                    service.Roles.Remove(toRemove);
                                }
                            }
                        }
                    }
                }
            }
            return services;
        }

        #endregion Private Methods
    }
}
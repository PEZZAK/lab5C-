namespace Lab5Films;

public class Director
{
    public Director()
    {
    }

    public Director(int id, string name, string country)
    {
        Id = id;
        Name = name;
        Country = country;
    }

    public int Id { get; set; }

    public string Name { get; set; } = string.Empty;

    public string Country { get; set; } = string.Empty;

    public override string ToString() => $"{Id,5} | {Name,-30} | {Country}";
}

namespace Lab5Films;

public class Genre
{
    public Genre()
    {
    }

    public Genre(int id, string name)
    {
        Id = id;
        Name = name;
    }

    public int Id { get; set; }

    public string Name { get; set; } = string.Empty;

    public override string ToString() => $"{Id,5} | {Name}";
}

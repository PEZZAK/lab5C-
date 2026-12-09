namespace Lab5Films;

public class Film
{
    public Film()
    {
    }

    public Film(
        int id,
        string title,
        int directorId,
        int year,
        int genreId,
        int durationSeconds,
        decimal budget,
        decimal revenue)
    {
        Id = id;
        Title = title;
        DirectorId = directorId;
        Year = year;
        GenreId = genreId;
        DurationSeconds = durationSeconds;
        Budget = budget;
        Revenue = revenue;
    }

    public int Id { get; set; }

    public string Title { get; set; } = string.Empty;

    public int DirectorId { get; set; }

    public int Year { get; set; }

    public int GenreId { get; set; }

    public int DurationSeconds { get; set; }

    public decimal Budget { get; set; }

    public decimal Revenue { get; set; }

    public override string ToString() =>
        $"{Id,5} | {Title,-35} | реж.: {DirectorId,4} | {Year} | жанр: {GenreId,3} | " +
        $"{DurationSeconds / 60,4} мин | бюджет: {Budget,12:N0} | сборы: {Revenue,13:N0}";
}

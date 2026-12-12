namespace Ferrum.Excel.Comparisons;

public static class ColumnSelection
{
    public static int[] Map(
        IReadOnlyList<string?> headers,
        IReadOnlyList<string> requested,
        string? filterColumn,
        out int filterIndex)
    {
        if (requested.Count == 0)
            throw new BaselineReadException("At least one column is required.");

        var positions = new Dictionary<string, List<int>>(StringComparer.Ordinal);
        for (var index = 0; index < headers.Count; index++)
        {
            var name = headers[index];
            if (string.IsNullOrEmpty(name))
                continue;
            if (!positions.TryGetValue(name, out var list))
            {
                list = new List<int>(1);
                positions.Add(name, list);
            }

            list.Add(index);
        }

        var mapped = new int[requested.Count];
        var seen = new HashSet<string>(StringComparer.Ordinal);
        for (var index = 0; index < requested.Count; index++)
        {
            var name = requested[index];
            if (string.IsNullOrEmpty(name))
                throw new BaselineReadException("A requested column name is empty.");
            if (!seen.Add(name))
                throw new BaselineReadException($"Duplicate requested column '{name}'.");
            mapped[index] = Resolve(positions, name);
        }

        filterIndex = filterColumn is null ? -1 : Resolve(positions, filterColumn);
        return mapped;
    }

    private static int Resolve(Dictionary<string, List<int>> positions, string name)
    {
        if (name.Length == 0)
            throw new BaselineReadException("A column name is empty.");
        if (!positions.TryGetValue(name, out var list))
            throw new BaselineReadException($"Header not found: {name}");
        if (list.Count != 1)
            throw new BaselineReadException($"Ambiguous header: {name}");
        return list[0];
    }
}

public sealed class BaselineReadException(string message) : Exception(message);

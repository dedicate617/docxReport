using CrossReportRunner.Models;

namespace CrossReportRunner.Engine;

public static class SamplingEngine
{
    public static TableData ApplySampling(TableData rawData, DsTableDefinition def)
    {
        if (!def.EnableSampling || rawData.Rows.Count <= 1)
            return rawData;

        int timeColIdx = rawData.Columns.FindIndex(c => c.Equals(def.SamplingField, StringComparison.OrdinalIgnoreCase));
        if (timeColIdx < 0) return rawData;

        var result = new TableData
        {
            Columns = new List<string>(rawData.Columns),
            Rows = new List<List<object?>>()
        };

        TimeSpan interval = GetInterval(def.TimeUnit, def.SamplingDistance);

        DateTime? lastSampleTime = null;

        foreach (var row in rawData.Rows)
        {
            var rawTimeVal = row[timeColIdx]?.ToString();
            if (string.IsNullOrEmpty(rawTimeVal) || !DateTime.TryParse(rawTimeVal, out var curTime))
                continue;

            if (!lastSampleTime.HasValue || curTime - lastSampleTime.Value >= interval)
            {
                result.Rows.Add(row);
                lastSampleTime = curTime;
            }
        }

        return result;
    }

    internal static TimeSpan GetInterval(TimeUnit unit, int distance) => unit switch
    {
        TimeUnit.Second => TimeSpan.FromSeconds(distance),
        TimeUnit.Minute => TimeSpan.FromMinutes(distance),
        TimeUnit.Hour => TimeSpan.FromHours(distance),
        TimeUnit.Day => TimeSpan.FromDays(distance),
        TimeUnit.Month => TimeSpan.FromDays(distance * 30),
        TimeUnit.Year => TimeSpan.FromDays(distance * 365),
        _ => TimeSpan.FromSeconds(distance)
    };
}

/// <summary>
/// Per-row sampling filter so callers can discard non-sampled rows while reading
/// the data reader, keeping only sampled rows in memory (low-memory acceptance).
/// </summary>
public sealed class StreamingSampler
{
    private readonly int _timeColIdx;
    private readonly TimeSpan _interval;
    private DateTime? _last;

    public StreamingSampler(IReadOnlyList<string> columns, DsTableDefinition def)
    {
        _timeColIdx = -1;
        for (int i = 0; i < columns.Count; i++)
        {
            if (columns[i].Equals(def.SamplingField, StringComparison.OrdinalIgnoreCase))
            {
                _timeColIdx = i;
                break;
            }
        }
        _interval = SamplingEngine.GetInterval(def.TimeUnit, def.SamplingDistance);
    }

    public bool Keep(List<object?> row)
    {
        if (_timeColIdx < 0) return true;
        var s = row[_timeColIdx]?.ToString();
        if (string.IsNullOrEmpty(s) || !DateTime.TryParse(s, out var t)) return false;
        if (!_last.HasValue || t - _last.Value >= _interval)
        {
            _last = t;
            return true;
        }
        return false;
    }
}

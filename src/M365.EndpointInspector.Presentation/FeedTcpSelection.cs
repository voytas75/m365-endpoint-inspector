using System.Globalization;
using System.Net;
using System.Net.Sockets;
using M365.EndpointInspector.Domain;

namespace M365.EndpointInspector.Presentation;

public enum FeedTcpResult { Invalid, Connected, Failed, TimedOut }

public sealed class FeedTcpSelection
{
    public const int TimeoutSeconds = 5;
    private readonly IReadOnlyList<PortRange> ports;
    public IReadOnlyList<string> Hosts { get; }
    public string ListedPorts { get; }
    public string? Unavailable { get; }

    private FeedTcpSelection(Endpoint entry)
    {
        Hosts = Array.AsReadOnly(entry.Source.TryGetProperty("urls", out var urls)
            ? urls.EnumerateArray().Select(value => value.GetString()!).Where(IsConcrete).Distinct(StringComparer.Ordinal).ToArray()
            : []);
        ports = entry.TcpPorts;
        ListedPorts = string.Join(", ", ports.Select(range => range.First == range.Last
            ? range.First.ToString(CultureInfo.InvariantCulture) : FormattableString.Invariant($"{range.First}-{range.Last}")));
        Unavailable = (Hosts.Count, ports.Count) switch
        {
            (0, 0) => "This entry has no concrete hostname or listed TCP port.",
            (0, _) => "This entry has no concrete hostname. Wildcards and IP ranges are not used.",
            (_, 0) => "This entry has no listed TCP port.",
            _ => null
        };
    }

    private static bool IsConcrete(string host)
    {
        var name = host.TrimEnd('.');
        return name.Contains('.') && !host.Contains('*') &&
            Uri.CheckHostName(host) == UriHostNameType.Dns && !IPAddress.TryParse(name, out _) &&
            name.Split('.').All(label => label.Length > 0 && label.All(c => char.IsAsciiLetterOrDigit(c) || c == '-'));
    }

    public static FeedTcpSelection? For(EndpointSnapshot? snapshot, Endpoint? entry, bool offlineDemo = false) =>
        snapshot != null && entry != null &&
        (offlineDemo ? snapshot.Provenance == "Synthetic" : snapshot.Provenance == "MicrosoftWorldwide") &&
        snapshot.Entries.TryGetValue(entry.Id, out var current) && ReferenceEquals(entry, current)
            ? new(entry) : null;

    private bool TryPort(string? host, string text, out int port)
    {
        port = 0;
        if (host == null || !Hosts.Contains(host, StringComparer.Ordinal) ||
            !int.TryParse(text, NumberStyles.None, CultureInfo.InvariantCulture, out int value) ||
            !ports.Any(range => range.First <= value && value <= range.Last)) return false;
        port = value;
        return true;
    }

    public string? Preview(string? host, string text) => TryPort(host, text, out int port)
        ? FormattableString.Invariant($"{host}:{port}") : null;

    public async Task<FeedTcpResult> ConnectAsync(string? host, string text,
        Func<string, int, CancellationToken, Task> connector)
    {
        if (!TryPort(host, text, out int port)) return FeedTcpResult.Invalid;
        using var deadline = new CancellationTokenSource(TimeSpan.FromSeconds(TimeoutSeconds));
        try
        {
            await connector(host!, port, deadline.Token).ConfigureAwait(false);
            return FeedTcpResult.Connected;
        }
        catch (OperationCanceledException) when (deadline.IsCancellationRequested) { return FeedTcpResult.TimedOut; }
        catch (SocketException) { return FeedTcpResult.Failed; }
    }
}

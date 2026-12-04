using System.Net.Sockets;
using System.Text.Json;
using M365.EndpointInspector.Domain;
using M365.EndpointInspector.Presentation;
using M365.EndpointInspector.Feed.Tests;

namespace M365.EndpointInspector.Presentation.Tests;

internal static class FeedTcpCases
{
    public static async Task Run()
    {
        using var data = JsonDocument.Parse("""
            [{"id":1,"serviceArea":"Common","category":"Allow","urls":["edge.example.test","*.example.test","192.0.2.1"],"tcpPorts":"443,5000-5002","udpPorts":"53"},
             {"id":2,"serviceArea":"Common","category":"Allow","ips":["192.0.2.0/24"],"udpPorts":"53"},
             {"id":3,"serviceArea":"Common","category":"Allow","urls":["other.example.test"],"udpPorts":"53"}]
            """);
        var now = DateTimeOffset.UtcNow;
        var feed = WorldwideImporter.Import(data.RootElement, new(WorldwideSource.MicrosoftWorldwide, "2026010100", now, now));
        var file = WorldwideImporter.ImportFile(data.RootElement, now, feed.Observation);
        Check.True(FeedTcpSelection.For(file, file.Entries[1]) == null);
        Check.True(FeedTcpSelection.For(feed, file.Entries[1]) == null);
        var missing = FeedTcpSelection.For(feed, feed.Entries[2])!;
        Check.True(missing.Unavailable!.Contains("hostname") && missing.Unavailable.Contains("TCP port"));
        Check.True(FeedTcpSelection.For(feed, feed.Entries[3])!.Unavailable!.Contains("TCP port"));
        var selection = FeedTcpSelection.For(feed, feed.Entries[1])!;
        Check.Equal("edge.example.test", selection.Hosts.Single());
        var calls = new List<(string, int)>();
        Task Fake(string host, int port, CancellationToken token)
        {
            calls.Add((host, port));
            return port == 443 ? Task.CompletedTask : Task.FromException(new SocketException());
        }
        Check.Equal("edge.example.test:443", selection.Preview("edge.example.test", "443"));
        foreach (var (host, port) in new[] { ("*.example.test", "443"), ("other.example.test", "443"), ("edge.example.test", "53"), ("edge.example.test", "5000-5002"), ("edge.example.test", "65536") })
        {
            Check.True(selection.Preview(host, port) == null);
            Check.Equal(FeedTcpResult.Invalid, await selection.ConnectAsync(host, port, Fake));
        }
        Check.Equal(0, calls.Count);
        Check.Equal(FeedTcpResult.Connected, await selection.ConnectAsync("edge.example.test", "443", Fake));
        Check.Equal(FeedTcpResult.Failed, await selection.ConnectAsync("edge.example.test", "5002", Fake));
        Check.Equal("(edge.example.test, 443),(edge.example.test, 5002)", string.Join(",", calls));
        Check.Equal(FeedTcpResult.TimedOut, await selection.ConnectAsync("edge.example.test", "443",
            (_, _, token) => Task.Delay(Timeout.InfiniteTimeSpan, token)).WaitAsync(TimeSpan.FromSeconds(8)));
    }
}

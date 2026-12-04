using System;
using System.ComponentModel;
using System.Net.Sockets;
using System.Threading;
using System.Threading.Tasks;
using System.Windows;
using System.Windows.Controls;
using M365.EndpointInspector.Presentation;

namespace M365.EndpointInspector.Wpf;

internal sealed class FeedTcpWindow : Window
{
    private readonly FeedTcpSelection selection;
    private readonly ComboBox hosts = new();
    private readonly TextBox port = new() { MaxLength = 5 };
    private readonly TextBlock preview = new() { TextWrapping = TextWrapping.Wrap };
    private readonly TextBlock status = new() { TextWrapping = TextWrapping.Wrap };
    private readonly Button connect = new() { Content = "Connect TCP", HorizontalAlignment = HorizontalAlignment.Left };
    private bool busy;

    public FeedTcpWindow(FeedTcpSelection selection)
    {
        this.selection = selection;
        Title = "Check entry TCP";
        Width = 480;
        SizeToContent = SizeToContent.Height;
        WindowStartupLocation = WindowStartupLocation.CenterOwner;
        ResizeMode = ResizeMode.NoResize;
        var panel = new StackPanel { Margin = new Thickness(16) };
        Content = panel;
#if OFFLINE_TCP_DEMO
        panel.Children.Add(new TextBlock { Text = "OFFLINE DEMO — simulated result; no connection is made.", TextWrapping = TextWrapping.Wrap });
#endif
        panel.Children.Add(new TextBlock
        {
            Text = $"Direct TCP connection from this computer (no HTTP proxy), with a {FeedTcpSelection.TimeoutSeconds}-second timeout. This does not test service health.",
            TextWrapping = TextWrapping.Wrap
        });
        if (selection.Unavailable is { } reason)
        {
            panel.Children.Add(new TextBlock { Text = reason, TextWrapping = TextWrapping.Wrap, Margin = new Thickness(0, 10, 0, 0) });
            return;
        }
        hosts.ItemsSource = selection.Hosts;
        panel.Children.Add(new Label { Content = "_Hostname", Target = hosts });
        panel.Children.Add(hosts);
        panel.Children.Add(new Label { Content = "_TCP port (enter one number)", Target = port });
        panel.Children.Add(new TextBlock { Text = $"Listed TCP ports: {selection.ListedPorts}", TextWrapping = TextWrapping.Wrap });
        panel.Children.Add(port);
        preview.Margin = new Thickness(0, 8, 0, 8);
        panel.Children.Add(preview);
        panel.Children.Add(connect);
        status.Margin = new Thickness(0, 8, 0, 0);
        panel.Children.Add(status);
        hosts.SelectionChanged += (_, _) => ShowPreview();
        port.TextChanged += (_, _) => ShowPreview();
        connect.Click += Connect_Click;
        ShowPreview();
    }

    private void ShowPreview()
    {
        var destination = selection.Preview(hosts.SelectedItem as string, port.Text);
        preview.Text = destination == null ? "Select a listed hostname and enter one listed TCP port." : $"Destination: {destination}";
        connect.IsEnabled = !busy && destination != null;
        status.Text = "";
    }

    private async void Connect_Click(object sender, RoutedEventArgs e)
    {
        var host = hosts.SelectedItem as string;
        string text = port.Text;
        if (busy || selection.Preview(host, text) is not { } destination) return;
        busy = true;
        connect.IsEnabled = hosts.IsEnabled = port.IsEnabled = false;
        status.Text = $"Connecting TCP: {destination}…";
        try
        {
            var result = await selection.ConnectAsync(host, text, ConnectSocketAsync);
            status.Text = result switch
            {
                FeedTcpResult.Connected => $"TCP connection succeeded: {destination}.",
                FeedTcpResult.TimedOut => $"TCP connection timed out: {destination}.",
                FeedTcpResult.Failed => $"TCP connection failed: {destination}.",
                _ => "Invalid destination. No connection attempted."
            };
#if OFFLINE_TCP_DEMO
            status.Text = $"Simulated: {status.Text}";
#endif
        }
        finally
        {
            busy = false;
            connect.IsEnabled = hosts.IsEnabled = port.IsEnabled = true;
        }
    }

    protected override void OnClosing(CancelEventArgs e)
    {
        base.OnClosing(e);
        if (busy) e.Cancel = true;
    }

    private static async Task ConnectSocketAsync(string host, int port, CancellationToken token)
    {
#if OFFLINE_TCP_DEMO
        await Task.Delay(250, token);
        if (port != 443) throw new SocketException((int)SocketError.ConnectionRefused);
#else
        using var client = new TcpClient();
        await client.ConnectAsync(host, port, token).ConfigureAwait(false);
#endif
    }
}

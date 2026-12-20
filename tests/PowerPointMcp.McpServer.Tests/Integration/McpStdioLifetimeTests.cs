// Copyright (c) Sbroenne. All rights reserved.
// Licensed under the MIT License.

using System.Diagnostics;
using System.Text.Json;
using Xunit.Abstractions;

namespace Sbroenne.PowerPointMcp.McpServer.Tests.Integration;

/// <summary>
/// Exercise the Windows stdin pipe used by real clients. In-memory transports bypass
/// this host path. No Office session is opened.
/// </summary>
[Collection("ProgramTransport")]
[Trait("Category", "Integration")]
[Trait("Layer", "McpServer")]
[Trait("Feature", "StdioLifetime")]
public sealed class McpStdioLifetimeTests(ITestOutputHelper output)
{
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    [Trait("Speed", "Slow")]
    public async Task IdleServer_BoundsResourcesAndStillAnswersPing(bool useDotnet)
    {
        int peakThreadGrowth = 0;
        int peakHandleGrowth = 0;
        await WithServerAsync(useDotnet, async (server, token) =>
        {
            await InitializeAsync(server, token);

            // Let startup work settle. A blocked probe per five-second tick used to
            // add roughly 15 threads and 60 handles over the following 75 seconds.
            await Task.Delay(TimeSpan.FromSeconds(20), token);
            var baseline = Sample(server, 0);
            for (int seconds = 5; seconds <= 75; seconds += 5)
            {
                await Task.Delay(TimeSpan.FromSeconds(5), token);
                var current = Sample(server, seconds);
                peakThreadGrowth = Math.Max(peakThreadGrowth, current.Threads - baseline.Threads);
                peakHandleGrowth = Math.Max(peakHandleGrowth, current.Handles - baseline.Handles);
            }

            await server.StandardInput.WriteLineAsync(
                """{"jsonrpc":"2.0","id":2,"method":"ping"}""".AsMemory(), token);
            await ExpectResultAsync(server, 2, token);
        });

        // Check growth after ping and EOF so a regression cannot mask a shutdown failure.
        Assert.True(peakThreadGrowth <= 6 && peakHandleGrowth <= 32,
            $"Peak idle growth: {peakThreadGrowth} threads, {peakHandleGrowth} handles.");
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    [Trait("Speed", "Fast")]
    public Task ClosingStdin_StopsServer(bool initialize) =>
        WithServerAsync(false, (server, token) =>
            initialize ? InitializeAsync(server, token) : Task.CompletedTask);

    private (int Threads, int Handles) Sample(Process server, int seconds)
    {
        server.Refresh();
        Assert.False(server.HasExited, "Server exited while stdin was still open.");
        int threads = server.Threads.Count;
        int handles = server.HandleCount;
        output.WriteLine($"idle +{seconds}s: {threads} threads, {handles} handles");
        return (threads, handles);
    }

    private static async Task InitializeAsync(Process server, CancellationToken token)
    {
        await server.StandardInput.WriteLineAsync(
            """{"jsonrpc":"2.0","id":1,"method":"initialize","params":{"protocolVersion":"2025-06-18","capabilities":{},"clientInfo":{"name":"stdio-test","version":"1"}}}""".AsMemory(), token);
        await ExpectResultAsync(server, 1, token);
        await server.StandardInput.WriteLineAsync(
            """{"jsonrpc":"2.0","method":"notifications/initialized","params":{}}""".AsMemory(), token);
    }

    private static async Task ExpectResultAsync(Process server, int id, CancellationToken token)
    {
        while (await server.StandardOutput.ReadLineAsync(token) is { } line)
        {
            using var message = JsonDocument.Parse(line);
            if (!message.RootElement.TryGetProperty("id", out var responseId))
                continue; // Server notification.

            Assert.Equal(id, responseId.GetInt32());
            Assert.True(message.RootElement.TryGetProperty("result", out _), line);
            return;
        }

        Assert.Fail($"EOF before JSON-RPC response {id}.");
    }

    private static async Task WithServerAsync(bool useDotnet, Func<Process, CancellationToken, Task> exercise)
    {
        string assembly = typeof(Program).Assembly.Location;
        var start = new ProcessStartInfo
        {
            FileName = useDotnet ? Environment.GetEnvironmentVariable("DOTNET_HOST_PATH") ?? "dotnet"
                : Path.ChangeExtension(assembly, ".exe"),
            UseShellExecute = false,
            CreateNoWindow = true,
            RedirectStandardInput = true,
            RedirectStandardOutput = true,
            RedirectStandardError = true
        };
        if (useDotnet)
            start.ArgumentList.Add(assembly);

        using var timeout = new CancellationTokenSource(TimeSpan.FromMinutes(3));
        using var server = Process.Start(start) ?? throw new InvalidOperationException("Could not start MCP server.");
        try
        {
            var errors = server.StandardError.ReadToEndAsync(timeout.Token);
            server.StandardInput.AutoFlush = true;
            await exercise(server, timeout.Token);
            server.StandardInput.Close();
            await server.WaitForExitAsync(timeout.Token).WaitAsync(TimeSpan.FromSeconds(15));
            Assert.True(server.ExitCode == 0, await errors);
        }
        finally
        {
            // Only the child we started, with its original process handle, on failure.
            if (!server.HasExited)
            {
                server.Kill();
                await server.WaitForExitAsync().WaitAsync(TimeSpan.FromSeconds(10));
            }
        }
    }
}

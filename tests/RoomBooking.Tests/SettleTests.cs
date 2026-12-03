using M365Graph;
using WinBackground;
using static RoomBooking.Tests.Make;

namespace RoomBooking.Tests;

/// <summary>The machine's wakes, made up: the last wake and no logon.</summary>
internal sealed class FakeWakes(Func<DateTime?> wake) : IWakeSource
{
    public DateTime? LastWakeUtc() => wake();
    public DateTime? LogonUtc() => null;
}

/// <summary>Settling.Window is one per process (from settle_minutes), so these run on their own.</summary>
[CollectionDefinition("Settling", DisableParallelization = true)]
public sealed class SettlingCollection;

/// <summary>A run just after a wake or logon (background-tools-lib's Settle): a network or sign-in failure is tried
/// again quietly within settle_minutes, and counted only once they've passed.</summary>
[Collection("Settling")]
public sealed class SettleTests
{
    /// <summary>For tests that aren't about settling: never a window, whatever the machine did a moment ago.</summary>
    internal static readonly SettleOptions Off = new() { Window = TimeSpan.Zero };

    private DateTime utc = new(2026, 11, 23, 9, 0, 0, DateTimeKind.Utc);
    private readonly List<TimeSpan> waits = [];
    private readonly List<string> notes = [];

    private int Run(Config config, FakeCalendar calendar, DateTime? wokeUtc = null, int clearAfter = int.MaxValue)
    {
        var woke = wokeUtc ?? utc.AddMinutes(-1);
        var output = new StringWriter();
        return Cli.Run(["--config", config.Path, "run"], new CliHost
        {
            Out = output, Err = output, Env = _ => null, Now = () => Now, Calendar = _ => calendar, Sleep = _ => { }, Lock = false,
            Notify = (title, lines) => notes.Add(title + ": " + string.Join(" | ", lines)),
            Settle = new SettleOptions
            {
                What = "run",
                Settling = new Settling(new FakeWakes(() => woke), () => utc, TimeSpan.Zero),
                Delay = (wait, _) =>
                {
                    waits.Add(wait);
                    utc += wait;
                    if (waits.Count >= clearAfter)
                        calendar.PlanFails = null;
                    return Task.CompletedTask;
                },
            },
        });
    }

    private static string Log(Config config) => File.Exists(config.LogFile) ? File.ReadAllText(config.LogFile) : "";

    [Fact]
    public void A_network_failure_just_after_waking_is_retried_quietly_and_the_room_is_booked_once()
    {
        var (config, calendar, _) = Setup(extra: "mode = \"act\"");
        calendar.Items.Add(Meeting("My review", At(Thu, 13), 30, "me", "sam", "jo"));
        calendar.PlanFails = new HttpRequestException(HttpRequestError.NameResolutionError, "No such host is known. (graph.microsoft.com:443)");
        Assert.Equal(0, Run(config, calendar, clearAfter: 2));
        Assert.Equal([TimeSpan.FromSeconds(15), TimeSpan.FromSeconds(30)], waits);
        Assert.Contains("settle: held, not notified: run failed", Log(config));
        Assert.Contains("settle: run worked on try 3", Log(config));
        Assert.DoesNotContain("run failed:", Log(config));
        Assert.Empty(notes);
        Assert.Single(calendar.Writes);
    }

    [Fact]
    public void Graph_throttling_just_after_waking_is_held_and_the_room_is_booked_once()
    {
        // 0.3.2 (background-tools-lib e359e59): a 429 reading the calendar, as on a wake when every tool runs at once,
        // is held like the network.
        var (config, calendar, _) = Setup(extra: "mode = \"act\"");
        calendar.Items.Add(Meeting("My review", At(Thu, 13), 30, "me", "sam", "jo"));
        calendar.PlanFails = new GraphRequestException(System.Net.HttpStatusCode.TooManyRequests, "GET", "/me/calendarView",
            """{"error":{"code":"TooManyRequests","message":"ApplicationThrottled"}}""", TimeSpan.FromSeconds(10));
        Assert.Equal(0, Run(config, calendar, clearAfter: 2));
        Assert.Equal([TimeSpan.FromSeconds(15), TimeSpan.FromSeconds(30)], waits);
        Assert.Contains("settle: held, not notified: run failed", Log(config));
        Assert.Contains("(throttled: ", Log(config));
        Assert.Contains("settle: run worked on try 3", Log(config));
        Assert.DoesNotContain("run failed:", Log(config));
        Assert.Empty(notes);
        Assert.Single(calendar.Writes);
    }

    [Fact]
    public void A_sign_in_still_failing_after_the_window_is_notified_once_with_when_it_started()
    {
        var (config, calendar, _) = Setup(extra: "mode = \"act\"");
        calendar.PlanFails = new SignInNeededException("No cached sign-in.");
        Assert.Equal(2, Run(config, calendar));
        Assert.True(utc >= new DateTime(2026, 11, 23, 9, 4, 0, DateTimeKind.Utc), "kept trying until the window had passed");
        Assert.Contains("run failed: SignInNeededException: No cached sign-in. (also failing since", Log(config));
        Assert.Contains("No cached sign-in. (also failing since", Assert.Single(notes));
    }

    [Fact]
    public void Outside_the_window_a_failure_is_counted_at_once_and_settle_minutes_0_turns_it_off()
    {
        var (config, calendar, _) = Setup(extra: "mode = \"act\"");
        calendar.PlanFails = new HttpRequestException(HttpRequestError.NameResolutionError, "no network");
        Assert.Equal(1, Run(config, calendar, wokeUtc: utc.AddMinutes(-20)));
        Assert.Empty(waits);
        Assert.Contains("run failed: HttpRequestException: no network", Log(config));

        (config, calendar, _) = Setup(extra: "mode = \"act\"\nsettle_minutes = 0");
        calendar.PlanFails = new HttpRequestException(HttpRequestError.NameResolutionError, "no network");
        Assert.Equal(1, Run(config, calendar));
        Assert.Empty(waits);
    }

    [Fact]
    public void Settle_minutes_out_of_range_is_a_settings_error()
    {
        var error = Assert.Throws<UsageException>(() => Setup(extra: "mode = \"act\"\nsettle_minutes = 61"));
        Assert.Contains("settle_minutes should be a whole number of minutes from 0 to 60", error.Message);
        Settling.Window = TimeSpan.FromMinutes(Settling.DefaultMinutes);
    }
}

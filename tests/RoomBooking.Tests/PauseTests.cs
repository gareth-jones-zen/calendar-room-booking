using System.Text.Json.Nodes;
using MeetingRooms;
using WinBackground;
using static RoomBooking.Tests.Make;

namespace RoomBooking.Tests;

/// <summary>0.4.0: the pause gate (background-tools-lib's WriteDoor) before every room request. A run is unattended
/// (Actor.Auto): paused, it asks no room, records nothing, and the first run after the pause judges the meetings afresh.
/// `book --yes` is by hand (Actor.Hand): a soft pause lets it go, a hard one refuses it with exit 2. Every person, room
/// and meeting here is made up.</summary>
public sealed class PauseTests
{
    private static readonly DateTimeOffset Since = new(Now.AddHours(-1));

    private static (Config Config, FakeCalendar Calendar, string Folder) Act() =>
        Setup(extra: "mode = \"act\"\npause_file = \"pause.json\"\njournal_file = \"journal.jsonl\"");

    private static void Pause(string folder, string scope = "all", bool hard = false) =>
        File.WriteAllBytes(Path.Combine(folder, "pause.json"), PauseState.Empty.With(scope, Since, null, "Kestrel week", hard).ToBytes());

    private static string Run(ICalendar calendar, Config config, out int code, params string[] args) => RunAt(Now, calendar, config, out code, args);

    private static string RunAt(DateTime now, ICalendar calendar, Config config, out int code, params string[] args)
    {
        var output = new StringWriter();
        code = Cli.Run(["--config", config.Path, .. args], new CliHost
        {
            Out = output, Err = output, Env = _ => null, Now = () => now, Calendar = _ => calendar, Sleep = _ => { },
            Notify = (_, _) => { }, Lock = false, Settle = SettleTests.Off,
        });
        return output.ToString();
    }

    private static List<JsonObject> Items(string folder, string source) =>
        new ReviewQueue.QueueFile(Path.Combine(folder, "review.json")).Items(source).ToList();

    private static string Log(string folder) => File.ReadAllText(Path.Combine(folder, "log.txt"));

    [Fact]
    public void Paused_a_run_asks_no_room_records_nothing_and_after_the_pause_books_them()
    {
        var (config, calendar, folder) = Act();
        calendar.Items.Add(Meeting("My 1:1", At(Thu, 9), 30, "me", "sam"));
        calendar.Items.Add(Meeting("Boss 1:1", At(Thu, 10), 30, "boss"));
        calendar.Accepting.Add("booth3.9@example.com");
        Pause(folder);

        var plan = Run(calendar, config, out _, "plan");
        Assert.Contains("Paused (all) since 08:00, until resumed: Kestrel week: a run books nothing until it ends.", plan);

        var output = Run(calendar, config, out var code, "run");
        Assert.Equal(0, code);
        Assert.Empty(calendar.Writes);
        Assert.Contains("Paused (all) since 08:00, until resumed: Kestrel week: held, nothing sent.", output);
        Assert.Contains("My 1:1: Booth 3.9 not asked while paused.", output);
        Assert.Contains("nothing booked; paused: would ask 2 rooms, nothing sent", output);
        Assert.Contains("room request: held, nothing sent (paused (all) since 08:00, until resumed: Kestrel week; by auto)", Log(folder));
        Assert.Empty(State.Load(config.StateFile).Attempts(calendar.Items[0].Key));
        Assert.False(File.Exists(Path.Combine(folder, "journal.jsonl")));
        Assert.Empty(Items(folder, "pause"));   // re-derived: nothing to raise

        File.Delete(Path.Combine(folder, "pause.json"));
        output = Run(calendar, config, out code, "run");
        Assert.Equal(0, code);
        Assert.Equal(["add Booth 3.9 to My 1:1", "forward Boss 1:1 to Booth 3.9"], calendar.Writes);
        Assert.DoesNotContain("paused", output);
    }

    [Fact]
    public void Ask_mode_still_raises_its_items_while_paused_and_another_tools_pause_holds_nothing()
    {
        var (config, calendar, folder) = Setup(extra: "mode = \"ask\"\npause_file = \"pause.json\"");
        calendar.Items.Add(Meeting("Peer 1:1", At(Thu, 11), 30, "alex"));
        Pause(folder);
        Run(calendar, config, out var code, "run");
        Assert.Equal(0, code);
        Assert.Single(Items(folder, "calendar-room-booking"));

        var (act, actCalendar, actFolder) = Act();
        actCalendar.Items.Add(Meeting("My 1:1", At(Thu, 9), 30, "me", "sam"));
        Pause(actFolder, "calendar-bank-holidays");
        Run(actCalendar, act, out code, "run");
        Assert.Equal(0, code);
        Assert.Single(actCalendar.Writes);
    }

    [Fact]
    public void A_pause_taken_after_a_decline_leaves_the_next_room_for_later_without_giving_up()
    {
        var (config, calendar, folder) = Act();
        calendar.Items.Add(Meeting("My review", At(Thu, 13), 30, "me", "sam", "jo"));
        calendar.Accepting.Add("room3.2@example.com");
        var pausing = new PausingCalendar(new DecliningCalendar(calendar, "room3.1@example.com"), () => Pause(folder));
        var output = Run(pausing, config, out var code, "run");
        Assert.Equal(0, code);
        Assert.Equal(["add Room 3.1 to My review"], calendar.Writes);
        Assert.Contains("Room 3.2 not asked while paused.", output);
        Assert.DoesNotContain(Items(folder, "calendar-room-booking"), i => (string)i["type"]! == "no-room");

        // Resumed, once the declined room's wait is over (answer_wait_minutes, as without a pause): the next room.
        File.Delete(Path.Combine(folder, "pause.json"));
        RunAt(Now.AddMinutes(15), calendar, config, out code, "run");
        Assert.Equal(0, code);
        Assert.Equal(["add Room 3.1 to My review", "add Room 3.2 to My review"], calendar.Writes);
    }

    [Fact]
    public void Book_yes_goes_through_a_soft_pause_and_a_hard_one_refuses_it_with_exit_2()
    {
        var (config, calendar, folder) = Act();
        calendar.Items.Add(Meeting("Peer 1:1", At(Thu, 11), 30, "alex"));

        Pause(folder, hard: true);
        var preview = Run(calendar, config, out var code, "book", "2026-11-26 11:00");
        Assert.Equal(0, code);
        Assert.Contains("Paused hard (all) since 08:00, until resumed: Kestrel week: --yes is refused while it lasts.", preview);
        var output = Run(calendar, config, out code, "book", "2026-11-26 11:00", "--yes");
        Assert.Equal(2, code);
        Assert.Empty(calendar.Writes);
        Assert.Contains("Paused hard (all) since 08:00, until resumed: Kestrel week: held, nothing sent. `right-hand resume` first.", output);
        Assert.Contains("room request: held, nothing sent", Log(folder));
        Assert.Empty(State.Load(config.StateFile).Attempts(calendar.Items[0].Key));
        Assert.Empty(Items(folder, "pause"));   // by hand: the person is there

        Pause(folder);
        preview = Run(calendar, config, out _, "book", "2026-11-26 11:00");
        Assert.Contains("Kestrel week: --yes still books it, as you run it by hand.", preview);
        output = Run(calendar, config, out code, "book", "2026-11-26 11:00", "--yes");
        Assert.Equal(0, code);
        Assert.Equal(["forward Peer 1:1 to Room 3.1"], calendar.Writes);
        Assert.Contains("Kestrel week: this goes because you ran it by hand.", output);
        Assert.Equal(ActivityJournal.By.Hand, Assert.Single(new ActivityJournal.Journal(Path.Combine(folder, "journal.jsonl")).Read()).By);
    }

    [Fact]
    public void A_pause_file_that_wont_read_holds_a_run_and_book_yes()
    {
        var (config, calendar, folder) = Act();
        calendar.Items.Add(Meeting("My 1:1", At(Thu, 9), 30, "me", "sam"));
        File.WriteAllText(Path.Combine(folder, "pause.json"), "{\"version\": 99}");

        var output = Run(calendar, config, out var code, "run");
        Assert.Equal(0, code);
        Assert.Empty(calendar.Writes);
        Assert.Contains("The pause file", output);

        output = Run(calendar, config, out code, "book", "2026-11-26 09:00", "--yes");
        Assert.Equal(2, code);
        Assert.Empty(calendar.Writes);
        Assert.Contains("`right-hand resume` rewrites it.", output);
    }

    [Fact]
    public void Capabilities_says_pause()
    {
        var output = new StringWriter();
        Assert.Equal(0, Cli.Run(["capabilities"], new CliHost { Out = output, Err = output, Env = _ => null }));
        Assert.Equal("pause\n", output.ToString().ReplaceLineEndings("\n"));
    }
}

/// <summary>Writes a pause after the first room is added to a meeting: a pause taken mid-run.</summary>
internal sealed class PausingCalendar(ICalendar inner, Action pause) : ICalendar
{
    private bool paused;
    public string Me() => inner.Me();
    public IReadOnlyList<Segment> WorkPlan(DateOnly first, DateOnly last) => inner.WorkPlan(first, last);
    public IReadOnlyList<Meeting> Events(DateOnly first, DateOnly last) => inner.Events(first, last);
    public Meeting? Event(string id) => inner.Event(id);
    public IReadOnlyDictionary<string, IReadOnlyList<ScheduleItem>?> RoomSchedules(IReadOnlyList<string> addresses, DateTime from, DateTime to) =>
        inner.RoomSchedules(addresses, from, to);
    public void Forward(Meeting meeting, Room room, string comment) => inner.Forward(meeting, room, comment);

    public void AddRoom(Meeting meeting, Room room, IReadOnlyCollection<string> drop)
    {
        inner.AddRoom(meeting, room, drop);
        if (!paused)
            pause();
        paused = true;
    }
}

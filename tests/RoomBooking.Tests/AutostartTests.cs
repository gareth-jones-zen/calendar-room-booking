using WinBackground;
using static RoomBooking.Tests.Make;

namespace RoomBooking.Tests;

/// <summary>A change Task Scheduler refuses is one line and exit 1, never a stack trace. A fake task throughout: no
/// real scheduled task is touched.</summary>
public sealed class AutostartTests
{
    /// <summary>A task whose every change Task Scheduler refuses.</summary>
    private sealed class RefusingTask(TaskChangeException refusal) : ITask
    {
        public string Name => Cli.TaskName;
        public string Enable(string exe, IReadOnlyList<string> args, string? workingDir) => throw refusal;
        public string Enable(string exe, IReadOnlyList<string> args, string? workingDir, TaskSchedule schedule) => throw refusal;
        public bool Disable() => throw refusal;
        public bool Stop() => throw refusal;
        public bool Restart() => throw refusal;
        public IReadOnlyDictionary<string, string>? Status() => null;
    }

    private static (int Code, string Out, string Err) Autostart(TaskChangeException refusal, string action)
    {
        var (config, _, folder) = Setup();
        var output = new StringWriter { NewLine = "\n" };
        var errors = new StringWriter { NewLine = "\n" };
        var code = Cli.Run(["--config", config.Path, "autostart", action], new CliHost
        {
            Out = output, Err = errors, Env = _ => null, Lock = false, ProgramDir = folder, Task = () => new RefusingTask(refusal),
        });
        return (code, output.ToString(), errors.ToString());
    }

    [Fact]
    public void A_refused_autostart_on_is_one_line_and_exit_1()
    {
        var (code, output, error) = Autostart(new TaskChangeException("Couldn't create the task: Access is denied", retry: true), "on");
        Assert.Equal(1, code);
        Assert.Equal("", output);
        Assert.Equal("Couldn't create the task: Access is denied. Run `autostart on` again in a minute.\n", error);
    }

    [Fact]
    public void Another_copys_task_and_a_refused_off_or_restart_are_one_line_too()
    {
        var elsewhere = new TaskOwnedElsewhereException(Cli.TaskName, "\\", @"C:\other\calendar-room-booking.exe", "It runs another copy's exe.");
        var (code, _, error) = Autostart(elsewhere, "on");
        Assert.Equal((1, "It runs another copy's exe.\n"), (code, error));
        var busy = new TaskChangeException("Couldn't remove the task: busy", retry: true);
        (code, _, error) = Autostart(busy, "off");
        Assert.Equal((1, "Couldn't remove the task: busy. Run `autostart off` again in a minute.\n"), (code, error));
        (code, _, error) = Autostart(busy, "restart");
        Assert.Equal((1, "Couldn't remove the task: busy. Run `autostart restart` again in a minute.\n"), (code, error));
    }
}

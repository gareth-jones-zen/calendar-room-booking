namespace RoomBooking.Tests;

/// <summary>Every folder a test makes comes from TestTemp (background-tools-lib), so a run leaves nothing in %TEMP%.</summary>
public sealed class TempUseTests
{
    [Fact]
    public void Only_TestTemp_asks_where_the_temp_folder_is() => TestTemp.AssertNoDirectTempUse(TestTemp.ProjectFolder);
}

using RipDisc.Core;

namespace RipDisc.WinForms.Ui;

/// <summary>Opens the picked drive's tray. Never a drive a rip is using, in this window or outside it.</summary>
internal sealed class EjectButton : FlatButton
{
    private readonly Func<string?> _drive;
    private readonly Func<Task<DrivesBusy>> _busy;
    private readonly Action<string> _say;

    /// <summary>Opens the tray; for tests.</summary>
    internal Func<string, string?> OpenTray { get; set; } = DiscTray.Open;

    /// <summary>The tray of this drive has just opened.</summary>
    public event Action<string>? Opened;

    /// <param name="drive">The picked drive's letter ("D:"), if any.</param>
    /// <param name="busy">The drives in use, this tab's own rip included.</param>
    /// <param name="say">Where the outcome is shown.</param>
    public EjectButton(Func<string?> drive, Func<Task<DrivesBusy>> busy, Action<string> say)
    {
        (_drive, _busy, _say) = (drive, busy, say);
        Text = "Eject";
        AutoSize = true;
        AccessibleName = "Eject the disc";
        Click += async (_, _) => await EjectAsync();
    }

    internal async Task EjectAsync()
    {
        if (_drive() is not { } letter)
        {
            _say("Pick a disc drive first.");
            return;
        }
        var name = NameDriveDialog.Names.Called(letter);
        Enabled = false;
        try
        {
            var busy = await _busy();
            if (IsDisposed)
                return;
            if (busy.Drives.Contains(letter, StringComparer.OrdinalIgnoreCase))
            {
                _say($"{name} is ripping, so it was not opened. Cancel that rip first.");
                return;
            }
            if (busy.UnknownMakeMkvRips > 0 && MessageBox.Show(FindForm(), $"MakeMKV is ripping, but which drive it uses could not be told. If it is {name}, ejecting spoils that rip.\n\nEject {name}?",
                "RipDisc", MessageBoxButtons.YesNo, MessageBoxIcon.Warning, MessageBoxDefaultButton.Button2) != DialogResult.Yes)
                return;
            _say($"Ejecting {name}...");
            var opening = Task.Run(() => OpenTray(letter));
            var answered = await Task.WhenAny(opening, Task.Delay(TimeSpan.FromSeconds(20))) == opening;
            if (IsDisposed)
                return;
            _say(!answered ? $"{name} does not answer. Press the button on the drive itself."
                : opening.Result is { } why ? $"{name} did not open: {why}" : $"{name} is open.");
            if (answered && opening.Result == null)
            {
                Opened?.Invoke(letter);
                Text = "\u2713 Open";
                await Task.Delay(TimeSpan.FromSeconds(4));
            }
        }
        finally
        {
            if (!IsDisposed)
            {
                Text = "Eject";
                Enabled = true;
            }
        }
    }
}

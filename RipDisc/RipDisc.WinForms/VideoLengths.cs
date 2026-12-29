namespace RipDisc.WinForms;

/// <summary>Videos' lengths as Explorer shows them.</summary>
internal static class VideoLengths
{
    public static Task<IReadOnlyDictionary<string, TimeSpan>> ReadAsync(string folder, IEnumerable<string> names)
    {
        var done = new TaskCompletionSource<IReadOnlyDictionary<string, TimeSpan>>();
        // The shell's objects need a thread of this kind
        var thread = new Thread(() =>
        {
            var lengths = new Dictionary<string, TimeSpan>(StringComparer.OrdinalIgnoreCase);
            try
            {
                dynamic shell = Activator.CreateInstance(Type.GetTypeFromProgID("Shell.Application")!)!;
                dynamic place = shell.NameSpace(folder);
                foreach (var name in names)
                    if (place?.ParseName(name)?.ExtendedProperty("System.Media.Duration") is { } ticks)
                        lengths[name] = TimeSpan.FromTicks(Convert.ToInt64(ticks));
            }
            catch (Exception ex) when (ex is System.Runtime.InteropServices.COMException or Microsoft.CSharp.RuntimeBinder.RuntimeBinderException or ArgumentException) { }
            done.SetResult(lengths);
        }) { IsBackground = true };
        thread.SetApartmentState(ApartmentState.STA);
        thread.Start();
        return done.Task;
    }

    public static string Text(TimeSpan length) => length.ToString(length.TotalHours >= 1 ? @"h\:mm\:ss" : @"m\:ss");
}

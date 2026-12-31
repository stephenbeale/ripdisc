namespace RipDisc.Core;

/// <summary>Something the Windows app's Help can open or point to.</summary>
public enum HelpAction
{
    // Of the window
    NewTab, CloseTab, MusicCd, Logs, Settings, Look, About,
    // Of a rip tab
    RenameEpisodes, NameWhenDone, DiscDrive, FromDisc, Eject, DriveName, Title, Series, StartRip, CancelRip,
    OutputPlace, OutputFolder, TemporaryFiles, LibraryStyle, Quality, Bluray, EncodeLater, ProcessQueue, OpenWhenDone, SaveDefaults
}

/// <param name="Words">Other words people may look for.</param>
public sealed record HelpTopic(HelpAction Action, string Name, string Does, string Words);

/// <summary>The Help list of the Windows app and its search, which forgives a slip of the keyboard.</summary>
public static class HelpTopics
{
    public static readonly IReadOnlyList<HelpTopic> All = new HelpTopic[]
    {
        new(HelpAction.RenameEpisodes, "Rename episodes", "Name the episodes of a series you have already ripped", "name names tv show season file files number numbers title titles wrong"),
        new(HelpAction.StartRip, "Start a rip", "Copy the disc and make the MP4 files", "begin go dvd movie film copy convert ripping"),
        new(HelpAction.CancelRip, "Cancel a rip", "Stop the rip in this tab", "stop end abort quit"),
        new(HelpAction.DiscDrive, "Choose the disc drive", "The drive that holds the DVD or Blu-ray", "pick select input optical source"),
        new(HelpAction.Eject, "Eject a disc", "Opens the picked drive; a drive that is ripping stays shut", "open tray remove take out drive disc cd dvd"),
        new(HelpAction.FromDisc, "Read the title from the disc", "Fill in the title from the disc's label", "label detect suggested"),
        new(HelpAction.Title, "Title and year", "Type the name, or look it up", "imdb search find film movie name look up lookup poster add year folder"),
        new(HelpAction.Series, "TV series, season and disc number", "Tick TV series to set the season and disc", "tv show episodes box set specials extras"),
        new(HelpAction.NameWhenDone, "Name the episodes when a rip is done", "Offers the new names after each series rip", "rename automatic tv series"),
        new(HelpAction.OutputPlace, "Where the files are saved", "The drive or folder for the finished files", "output save destination location disk hard library path"),
        new(HelpAction.OutputFolder, "Save into your own folder", "Pick any folder for the finished files", "output destination directory browse location"),
        new(HelpAction.TemporaryFiles, "Temporary files folder", "Where the large MKV files go until they are encoded", "temp mkv space directory work disk full"),
        new(HelpAction.LibraryStyle, "File names for Jellyfin or Plex", "How the finished files are named", "naming style library media server"),
        new(HelpAction.Quality, "Picture and sound quality", "Standard, High or Highest", "encode encoding handbrake surround video audio size preset"),
        new(HelpAction.Bluray, "Rip a Blu-ray", "Tick This is a Blu-ray", "bluray bd subtitles"),
        new(HelpAction.EncodeLater, "Rip now, encode later", "Add the encode to the queue", "queue wait overnight batch"),
        new(HelpAction.ProcessQueue, "Process the queue", "Encode everything that is waiting", "encode run start later batch"),
        new(HelpAction.OpenWhenDone, "Open the finished files without asking", "Opens the folder after a rip or a rename", "show folder ask question explorer"),
        new(HelpAction.DriveName, "Name a drive", "Give a drive your own name", "label rename call nickname"),
        new(HelpAction.SaveDefaults, "Save as defaults", "Start new tabs with these choices", "remember default preferences options"),
        new(HelpAction.MusicCd, "Rip a music CD, audiobook or course", "Press Music CD above the drive, or open a Music tab here", "audio cd album flac mp3 song songs ripaudio language lessons spoken talking book books"),
        new(HelpAction.NewTab, "New tab", "Rip another disc at the same time (Ctrl+T)", "second another add two"),
        new(HelpAction.CloseTab, "Close this tab", "Asks first if a rip is running (Ctrl+W)", "remove exit"),
        new(HelpAction.Logs, "Logs", "What happened in recent rips", "log history error errors problem failed activity report"),
        new(HelpAction.Settings, "Settings", "Where MakeMKV and HandBrake are, and more", "options preferences setup makemkv handbrake tools configure config"),
        new(HelpAction.Look, "Dark or light look", "Switch the colours", "theme mode night colour color appearance black white"),
        new(HelpAction.About, "About and licence key", "The version, and where to enter a key", "license version help website")
    };

    // Left out, unless there is nothing else: "how do I rename" looks for "rename"
    private static readonly HashSet<string> Filler = new(StringComparer.OrdinalIgnoreCase)
    {
        "a", "an", "the", "is", "are", "do", "does", "i", "to", "how", "where", "what", "can", "my", "me", "of", "in", "it", "for", "and", "or", "this", "please"
    };

    /// <summary>
    /// The topics that match every word, best first; all of them for an empty search. When none
    /// does, those that match with a slip or two, and then those that match any of the longer words.
    /// </summary>
    public static IReadOnlyList<HelpTopic> Search(string text)
    {
        var words = Split(text);
        var telling = words.Where(w => !Filler.Contains(w)).ToList();
        if (telling.Count > 0)
            words = telling;
        if (words.Count == 0)
            return All;
        var longer = words.Where(w => w.Length > 2).ToList();
        return new[] { (words, false), (words, true), (longer, false), (longer, true) }
            .Select((w, i) => Ranked(w.Item1, typos: w.Item2, all: i < 2)).FirstOrDefault(found => found.Count > 0) ?? new();
    }

    private static List<HelpTopic> Ranked(IReadOnlyList<string> words, bool typos, bool all) =>
        All.Select(t => (Topic: t, Scores: words.Select(w => Score(t, w, typos)).ToList()))
            .Where(r => all ? r.Scores.All(s => s > 0) : r.Scores.Any(s => s > 0))
            .OrderByDescending(r => r.Scores.Sum()) // stable, so the list's own order decides a tie
            .Select(r => r.Topic).ToList();

    private static int Score(HelpTopic topic, string word, bool typos) =>
        Split(topic.Name).Any(w => Matches(w, word, typos)) ? 3
        : Split(topic.Words).Any(w => Matches(w, word, typos)) ? 2
        : Split(topic.Does).Any(w => Matches(w, word, typos)) ? 1 : 0;

    private static bool Matches(string word, string typed, bool typos) =>
        word.StartsWith(typed, StringComparison.OrdinalIgnoreCase) ||
        typos && typed.Length >= 4 && Slips(word, typed) <= (typed.Length >= 6 ? 2 : 1);

    private static List<string> Split(string text) =>
        text.Replace("Blu-ray", "bluray", StringComparison.OrdinalIgnoreCase).Replace("'", "")
            .Split(text.Where(c => !char.IsLetterOrDigit(c)).Append(' ').Distinct().ToArray(), StringSplitOptions.RemoveEmptyEntries).ToList();

    // Letters wrong, missing, extra or swapped with the next
    private static int Slips(string a, string b)
    {
        (a, b) = (a.ToLowerInvariant(), b.ToLowerInvariant());
        var d = new int[a.Length + 1, b.Length + 1];
        for (var i = 0; i <= a.Length; i++)
            d[i, 0] = i;
        for (var j = 0; j <= b.Length; j++)
            d[0, j] = j;
        for (var i = 1; i <= a.Length; i++)
        {
            for (var j = 1; j <= b.Length; j++)
            {
                d[i, j] = Math.Min(Math.Min(d[i - 1, j], d[i, j - 1]) + 1, d[i - 1, j - 1] + (a[i - 1] == b[j - 1] ? 0 : 1));
                if (i > 1 && j > 1 && a[i - 1] == b[j - 2] && a[i - 2] == b[j - 1])
                    d[i, j] = Math.Min(d[i, j], d[i - 2, j - 2] + 1);
            }
        }
        return d[a.Length, b.Length];
    }
}

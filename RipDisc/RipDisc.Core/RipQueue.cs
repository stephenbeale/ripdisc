using System.Text.Json;

namespace RipDisc.Core;

public class QueueEntry
{
    public string Title { get; set; } = string.Empty;
    public string? Year { get; set; }
    /// <summary>See <see cref="RipOptions.Folder"/>; missing in older jobs.</summary>
    public string? Folder { get; set; }
    public bool Series { get; set; }
    public int Season { get; set; }
    public bool SpecialsSeason { get; set; }
    public int Disc { get; set; } = 1;
    public string OutputDrive { get; set; } = "E:";
    public string MakeMkvOutputDir { get; set; } = string.Empty;
    /// <summary>Set when the user chose a separate folder; null means the one the title gives.</summary>
    public string? FinalOutputDir { get; set; }
    public bool Bluray { get; set; }

    /// <summary>The style picked for the rip; null in jobs queued without one (the config's is used).</summary>
    public string? LibraryStyle { get; set; }
    /// <summary>The encode quality picked for the rip; null in older jobs (Standard).</summary>
    public string? Quality { get; set; }
    public DateTime QueuedAt { get; set; }
}

/// <summary>The shared handbrake-queue.json file that -queue rips append to.</summary>
public class RipQueue
{
    private static readonly JsonSerializerOptions WriteOptions = new() { WriteIndented = true };

    public RipQueue(string queueFilePath)
    {
        QueueFilePath = queueFilePath;
    }

    public string QueueFilePath { get; }

    public bool Exists => File.Exists(QueueFilePath);

    public List<QueueEntry> Read()
    {
        if (!File.Exists(QueueFilePath))
            return new List<QueueEntry>();
        return JsonSerializer.Deserialize<List<QueueEntry>>(File.ReadAllText(QueueFilePath)) ?? new List<QueueEntry>();
    }

    /// <summary>Appends an entry and returns the queue length afterwards.</summary>
    public int Append(QueueEntry entry)
    {
        Directory.CreateDirectory(Path.GetDirectoryName(QueueFilePath)!);

        // Lock file protects concurrent writes from parallel rip sessions
        var lockPath = QueueFilePath + ".lock";
        int count;
        using (new FileStream(lockPath, FileMode.OpenOrCreate, FileAccess.ReadWrite, FileShare.None))
        {
            var queue = Read();
            queue.Add(entry);
            Write(queue);
            count = queue.Count;
        }

        try { File.Delete(lockPath); } catch { }
        return count;
    }

    /// <summary>Writes the queue back, deleting the file when it is empty.</summary>
    public void Write(List<QueueEntry> queue)
    {
        if (queue.Count > 0)
            File.WriteAllText(QueueFilePath, JsonSerializer.Serialize(queue, WriteOptions));
        else if (File.Exists(QueueFilePath))
            File.Delete(QueueFilePath);
    }
}

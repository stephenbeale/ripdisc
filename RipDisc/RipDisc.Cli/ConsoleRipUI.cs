using RipDisc.Core;

namespace RipDisc;

/// <summary>The console front end for the pipeline.</summary>
public class ConsoleRipUI : IRipUI
{
    private readonly object _consoleLock = new();

    // A progress line is redrawn in place (\r) rather than printed thousands of times;
    // the next ordinary line starts on a fresh row.
    private bool _progressShown;
    private string? _lastProgressText;

    private void EndProgressLine()
    {
        if (_progressShown)
        {
            Console.WriteLine();
            _progressShown = false;
            _lastProgressText = null;
        }
    }

    public void Write(string message, MessageKind kind = MessageKind.Info)
    {
        lock (_consoleLock)
        {
            EndProgressLine();
            switch (kind)
            {
                case MessageKind.Header: ConsoleHelper.WriteHeader(message); break;
                case MessageKind.Success: ConsoleHelper.WriteSuccess(message); break;
                case MessageKind.Error: ConsoleHelper.WriteError(message); break;
                case MessageKind.Warning: ConsoleHelper.WriteWarning(message); break;
                case MessageKind.Detail: ConsoleHelper.WriteGray(message); break;
                default: ConsoleHelper.WriteInfo(message); break;
            }
        }
    }

    private readonly ToolProgressReader _progress = new();

    public void WriteProcessOutput(string line)
    {
        var progress = _progress.Read(line);
        lock (_consoleLock)
        {
            if (progress == null)
            {
                EndProgressLine();
                Console.WriteLine(line);
                return;
            }
            var text = progress.Scanning ? "  MakeMKV: reading the disc..."
                : progress.Tool == ProgressTool.MakeMkv
                ? $"  MakeMKV: {progress.Percent:0}%"
                : $"  HandBrake: {progress.Percent:0}%" + (progress.Eta is { } eta ? $" - about {ToolProgress.FormatDuration(eta)} left" : "");
            if (text == _lastProgressText)
                return;
            Console.Write("\r" + text.PadRight(48));
            _progressShown = true;
            _lastProgressText = text;
        }
    }

    public void SetStatus(string status) => ConsoleHelper.SetWindowTitle(status);

    public bool Confirm(string prompt, bool defaultAnswer)
    {
        var hint = defaultAnswer ? "(Y/n)" : "(y/N)";
        while (true)
        {
            var response = ReadLine($"{prompt} {hint}: ");

            // Closed stdin is never consent - a piped blank line once started a real encode
            if (response == null)
                return false;

            response = response.Trim();
            if (response.Length == 0)
                return defaultAnswer;
            if (response.Equals("y", StringComparison.OrdinalIgnoreCase) || response.Equals("yes", StringComparison.OrdinalIgnoreCase))
                return true;
            if (response.Equals("n", StringComparison.OrdinalIgnoreCase) || response.Equals("no", StringComparison.OrdinalIgnoreCase))
                return false;

            Write("Please answer y or n.", MessageKind.Error);
        }
    }

    public int Choose(string prompt, IReadOnlyList<string> options)
    {
        Write("\n" + prompt, MessageKind.Header);
        for (int i = 0; i < options.Count; i++)
            Write($"  [{i + 1}] {options[i]}", MessageKind.Warning);
        Write("  [0] Cancel", MessageKind.Warning);

        while (true)
        {
            var response = ReadLine($"Enter 0-{options.Count}: ");
            if (response == null)
                return -1;

            if (int.TryParse(response.Trim(), out var number) && number >= 0 && number <= options.Count)
                return number - 1;

            Write($"Invalid choice. Please enter a number from 0 to {options.Count}.", MessageKind.Error);
        }
    }

    private string? ReadLine(string prompt)
    {
        lock (_consoleLock)
        {
            EndProgressLine();
            Console.Write(prompt);
        }
        return Console.ReadLine();
    }
}

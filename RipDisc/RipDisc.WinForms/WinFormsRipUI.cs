using RipDisc.Core;

namespace RipDisc.WinForms;

/// <summary>
/// The GUI front end for one tab's pipeline. The pipeline runs on a background task, so every
/// call is marshalled to the form's UI thread. Output is posted (BeginInvoke, keeps order);
/// questions block the pipeline thread until the user answers (Invoke).
/// </summary>
public class WinFormsRipUI : IRipUI
{
    private readonly RipSessionControl _form;

    public WinFormsRipUI(RipSessionControl form) => _form = form;

    public void Write(string message, MessageKind kind = MessageKind.Info) =>
        Post(() => _form.AppendLog(message, kind));

    // Progress lines move the progress bar instead of filling the log. Only a change of a
    // whole percent (or of HandBrake's estimate) is posted, so the UI thread is not flooded.
    private ToolProgressUpdate? _lastProgress;
    private readonly ToolProgressReader _progress = new();

    public void WriteProcessOutput(string line)
    {
        var progress = _progress.Read(line);
        if (progress == null)
        {
            Post(() => _form.AppendToolOutput(line));
            return;
        }
        var last = _lastProgress;
        if (last != null && last.Tool == progress.Tool && last.Scanning == progress.Scanning && (int)last.Percent == (int)progress.Percent && last.Eta == progress.Eta)
            return;
        _lastProgress = progress;
        Post(() => _form.ShowToolProgress(progress));
    }

    public void SetStatus(string status) =>
        Post(() => _form.SetRipStatus(status));

    public void SetStalled(TimeSpan? idle) =>
        Post(() => _form.ShowStalled(idle));

    public void SetSlow() => Post(System.Media.SystemSounds.Exclamation.Play);

    public bool Confirm(string prompt, bool defaultAnswer)
    {
        // A closed window or a dismissed dialog is never consent
        return Ask(() =>
        {
            var answer = MessageBox.Show(_form, prompt, "RipDisc", MessageBoxButtons.YesNo,
                MessageBoxIcon.Question,
                defaultAnswer ? MessageBoxDefaultButton.Button1 : MessageBoxDefaultButton.Button2);
            return answer == DialogResult.Yes;
        }, false);
    }

    public int Choose(string prompt, IReadOnlyList<string> options)
    {
        return Ask(() =>
        {
            using var dialog = new ChoiceDialog(prompt, options);
            return dialog.ShowDialog(_form) == DialogResult.OK ? dialog.SelectedIndex : -1;
        }, -1);
    }

    private bool FormGone => _form.IsDisposed || _form.Disposing || !_form.IsHandleCreated;

    private void Post(Action action)
    {
        if (FormGone)
            return;
        try
        {
            if (_form.InvokeRequired)
                _form.BeginInvoke(action);
            else
                action();
        }
        catch (InvalidOperationException) { } // handle destroyed while posting (ObjectDisposedException derives from it)
    }

    private T Ask<T>(Func<T> question, T whenGone)
    {
        if (FormGone)
            return whenGone;
        try
        {
            // A question from a tab in the background brings that tab to the front first
            T AskHere() { _form.RequestAttention(); return question(); }
            return _form.InvokeRequired ? (T)_form.Invoke(AskHere) : AskHere();
        }
        catch (InvalidOperationException) { return whenGone; }
    }
}

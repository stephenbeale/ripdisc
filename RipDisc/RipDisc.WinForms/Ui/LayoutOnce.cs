namespace RipDisc.WinForms.Ui;

/// <summary>
/// Shows a form with many nested boxes without the wait. Making it visible tells every control
/// inside so, and each of them made all the boxes around it lay themselves out again: about a
/// second for the DVD form. Held back, that is done once.
/// </summary>
internal static class LayoutOnce
{
    public static void Show(Control form)
    {
        if (form.Visible)
            return;
        var held = Hold(form);
        try { form.Visible = true; }
        finally { Release(held); }
        form.PerformLayout();
    }

    // The boxes made while a form is built. Only the window's thread builds forms.
    private static List<Control>? _building;

    /// <summary>
    /// Builds a form with every box in it held back: otherwise each thing added lays out all that is
    /// there already. Call Release when the form is filled in.
    /// </summary>
    public static IReadOnlyList<Control> Build(Control form, Action build)
    {
        var made = _building = new List<Control>();
        try { build(); }
        finally { _building = null; }
        made.AddRange(Hold(form));
        return made;
    }

    /// <summary>For a box that is being made: held back while a form is built, else left alone.</summary>
    public static void HoldBack(Control box)
    {
        if (_building == null)
            return;
        box.SuspendLayout();
        _building.Add(box);
    }

    /// <summary>Holds back the layout of a control and everything inside it, until Release.</summary>
    public static IReadOnlyList<Control> Hold(Control control)
    {
        var held = new List<Control>();
        void Add(Control c)
        {
            if (c.Controls.Count == 0)
                return;
            c.SuspendLayout();
            held.Add(c);
            foreach (Control inside in c.Controls)
                Add(inside);
        }
        Add(control);
        return held;
    }

    /// <summary>From the inside out. Nothing is laid out yet: call PerformLayout on the outermost one.</summary>
    public static void Release(IReadOnlyList<Control> held)
    {
        for (var i = held.Count - 1; i >= 0; i--)
            held[i].ResumeLayout(false);
    }
}

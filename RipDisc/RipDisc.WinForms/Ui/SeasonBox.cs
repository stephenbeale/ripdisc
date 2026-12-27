using System.Text.RegularExpressions;

namespace RipDisc.WinForms.Ui;

/// <summary>
/// The season as a counter. Below 1 come "0 extras" (the Season 0 folder for extras and
/// specials) and "None" (no season folder), said in words so they are not picked unnoticed.
/// </summary>
internal sealed class SeasonBox : NumericUpDown
{
    public SeasonBox()
    {
        Minimum = -1;
        Maximum = 99;
        Value = 1;
        Width = 84;
        AccessibleName = "Season";
    }

    /// <summary>Null for no season folder.</summary>
    [System.ComponentModel.DesignerSerializationVisibility(System.ComponentModel.DesignerSerializationVisibility.Hidden)]
    public int? Season
    {
        get => Value < 0 ? null : (int)Value;
        set => Value = Math.Clamp(value ?? -1, -1, 99);
    }

    protected override void UpdateEditText()
    {
        // A number being typed is read first, as the base class does
        if (UserEdit)
            ValidateEditText();
        ChangingText = true;
        Text = Value < 0 ? "None" : Value == 0 ? "0 extras" : ((int)Value).ToString(System.Globalization.CultureInfo.InvariantCulture);
    }

    protected override void ValidateEditText()
    {
        var typed = Regex.Match(Text, @"\d+");
        UserEdit = false; // before Value is read, which would come back here
        if (typed.Success)
            Value = int.TryParse(typed.Value, out var number) ? Math.Clamp(number, 0, 99) : 99;
        UpdateEditText();
    }
}

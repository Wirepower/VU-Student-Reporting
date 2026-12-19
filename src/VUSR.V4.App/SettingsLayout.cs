using System.Drawing;
using System.Windows.Forms;

namespace VUSR.SharePoint.App;

/// <summary>Shared Settings tab layout that stretches fields at 150% scaling and avoids last-row gaps.</summary>
internal static class SettingsLayout
{
    public static TabPage Page(string title, Control content)
    {
        var page = new TabPage(title) { Padding = new Padding(0) };
        content.Dock = DockStyle.Fill;
        page.Controls.Add(content);
        return page;
    }

    public static Panel ScrollHost(Control layout)
    {
        var scroll = new Panel { Dock = DockStyle.Fill, AutoScroll = true, Padding = new Padding(12, 10, 12, 10) };
        layout.Dock = DockStyle.Top;
        scroll.Controls.Add(layout);
        // 5 Dec 2026 build: the fields and hints use the whole tab width (General left a large empty area on the right and clipped the
        // Authority to Sit letters folder row). The hints wrap to the field column, so nothing runs off the right edge.
        void Fit()
        {
            if (layout is not TableLayoutPanel t) return;
            var col = Math.Max(240, scroll.ClientSize.Width - scroll.Padding.Horizontal - t.Padding.Horizontal - LabelColumn(t) - SystemInformation.VerticalScrollBarWidth - 8);
            foreach (Control c in t.Controls)
                if (c is Label { AutoSize: true } l && t.GetColumn(l) == 1 && l.MaximumSize.Width > 0 && l.MaximumSize.Width != col) l.MaximumSize = new Size(col, 0);
        }
        scroll.Resize += (_, _) => Fit(); scroll.HandleCreated += (_, _) => Fit();
        return scroll;
    }

    /// <summary>14 Dec 2026 (fixes): notes and status lines that wrapped at a fixed 500 to 800 pixels (an empty band to their right on a wide
    /// window) wrap at the width their panel gives them instead, worked out again whenever the panel is resized (and so after a scaling change,
    /// the same as a fresh start). Labels in a field grid are left to that grid (ScrollHost), and a label in a panel that sizes itself to its
    /// content keeps its fixed width (the two would chase each other).</summary>
    public static void WrapToWidth(Control root)
    {
        foreach (Control c in root.Controls)
        {
            if (c is Label { AutoSize: true } l && l.MaximumSize.Width >= 500 && l.MaximumSize.Height == 0) WrapLabel(l);
            if (c.HasChildren) WrapToWidth(c);
        }
    }

    static readonly System.Runtime.CompilerServices.ConditionalWeakTable<Label, object> Wrapped = new();

    static void WrapLabel(Label l)
    {
        if (Wrapped.TryGetValue(l, out _)) return;
        Wrapped.Add(l, new object());
        Control? hooked = null;
        void Fit()
        {
            if (l.IsDisposed || l.Parent is not { } p || p is TableLayoutPanel || (p.AutoSize && p.Dock == DockStyle.None)) return;
            var inside = p.ClientSize.Width - p.Padding.Horizontal - l.Margin.Horizontal;
            if (l.Dock == DockStyle.None && p is not FlowLayoutPanel) inside -= Math.Max(0, l.Left - p.Padding.Left);
            if (p is ScrollableControl { AutoScroll: true } sc && !sc.VerticalScroll.Visible) inside -= SystemInformation.VerticalScrollBarWidth;   // room for the bar when the page grows
            var width = Math.Max(120, inside);
            if (l.MaximumSize.Width != width) l.MaximumSize = new Size(width, 0);
        }
        void Attach()
        {
            if (hooked is not null) hooked.ClientSizeChanged -= OnParent;
            hooked = l.Parent;
            if (hooked is not null) hooked.ClientSizeChanged += OnParent;
            Fit();
        }
        void OnParent(object? s, EventArgs e) => Fit();
        l.ParentChanged += (_, _) => Attach();
        Attach();
    }

    static int LabelColumn(TableLayoutPanel t) => t.ColumnStyles.Count > 0 && t.ColumnStyles[0].SizeType == SizeType.Absolute ? (int)t.ColumnStyles[0].Width : 210;

    /// <summary>3.0.0 item 9: a scroll host for a tab whose content fills the page. The content keeps filling the width and height,
    /// and a vertical scroll bar appears when the window is shorter than the content needs.</summary>
    public static Panel FillScrollHost(Control content)
    {
        var host = new Panel { Dock = DockStyle.Fill, AutoScroll = true, Padding = Padding.Empty };
        content.Dock = DockStyle.Fill;
        host.Controls.Add(content);
        void Fit()
        {
            var min = Math.Max(NeededHeight(content), content.MinimumSize.Height);
            if (host.AutoScrollMinSize.Height != min) host.AutoScrollMinSize = new Size(0, min);
        }
        host.Layout += (_, _) => Fit();
        host.Resize += (_, _) => Fit();
        return host;
    }

    /// <summary>The height a filling panel needs: the lowest child that doesn't stretch with the page. A child that fills or is anchored
    /// to the bottom counts at its own minimum (at least 160 px), so the result never grows with the window.</summary>
    public static int NeededHeight(Control content)
    {
        var need = 0;
        foreach (Control c in content.Controls)
        {
            if (!c.Visible) continue;
            var stretches = c.Dock is DockStyle.Fill or DockStyle.Left or DockStyle.Right || (c.Dock == DockStyle.None && (c.Anchor & AnchorStyles.Bottom) != 0 && (c.Anchor & AnchorStyles.Top) != 0);
            var bottom = stretches ? c.Top + Math.Max(160, c.MinimumSize.Height) : c.Dock == DockStyle.Bottom ? 0 : c.Bottom;
            need = Math.Max(need, bottom);
        }
        foreach (Control c in content.Controls) if (c.Visible && c.Dock == DockStyle.Bottom) need += c.Height;
        return need + content.Padding.Bottom;
    }

    public static TableLayoutPanel Fields()
    {
        var layout = new TableLayoutPanel
        {
            AutoSize = true,
            ColumnCount = 2,
            Dock = DockStyle.Top,
            Padding = new Padding(0, 0, 8, 0)
        };
        layout.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 210));
        layout.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
        return layout;
    }

    public static int AddHeading(TableLayoutPanel layout, int row, string text)
    {
        layout.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        var heading = UiTheme.Heading(text);
        layout.Controls.Add(heading, 0, row);
        layout.SetColumnSpan(heading, 2);
        return row + 1;
    }

    public static int AddRow(TableLayoutPanel layout, int row, string label, Control field, string? hint = null, int hintWidth = 520)
    {
        layout.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        var lbl = new Label
        {
            Text = label,
            AutoSize = true,
            Anchor = AnchorStyles.Left | AnchorStyles.Top,
            Padding = new Padding(0, 8, 8, 0)
        };
        Stretch(field);
        field.Margin = new Padding(0, 4, 0, 2);
        layout.Controls.Add(lbl, 0, row);
        layout.Controls.Add(field, 1, row);
        row++;
        if (!string.IsNullOrEmpty(hint))
        {
            layout.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            var hintLbl = new Label
            {
                Text = hint,
                AutoSize = true,
                ForeColor = Color.FromArgb(80, 80, 80),
                MaximumSize = new Size(hintWidth, 0),
                Margin = new Padding(0, 0, 0, 6)
            };
            layout.Controls.Add(new Label(), 0, row);
            layout.Controls.Add(hintLbl, 1, row);
            row++;
        }
        return row;
    }

    public static int AddFull(TableLayoutPanel layout, int row, Control field, int column = 1)
    {
        layout.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        layout.Controls.Add(field, column, row);
        if (column == 0)
            layout.SetColumnSpan(field, 2);
        return row + 1;
    }

    public static void Stretch(Control field)
    {
        field.Anchor = AnchorStyles.Left | AnchorStyles.Right | AnchorStyles.Top;
        field.Dock = DockStyle.Fill;
    }

    public static TextBox Box() => new()
    {
        BorderStyle = BorderStyle.FixedSingle,
        Height = 26,
        Anchor = AnchorStyles.Left | AnchorStyles.Right | AnchorStyles.Top,
        Dock = DockStyle.Fill
    };

    /// <summary>
    /// Two-column grid whose last row does not swallow leftover height, so labels stay
    /// on the same row as their fields (fixes the Teachers Position gap).
    /// </summary>
    public static TableLayoutPanel AlignedGrid(params (string Label, Control Field)[] rows)
    {
        var layout = new TableLayoutPanel
        {
            AutoSize = false,
            ColumnCount = 2,
            Dock = DockStyle.Fill,
            Padding = new Padding(0, 8, 0, 8)
        };
        layout.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 200));
        layout.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
        for (var i = 0; i < rows.Length; i++)
        {
            layout.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            var label = new Label
            {
                Text = rows[i].Label,
                AutoSize = true,
                Anchor = AnchorStyles.Left | AnchorStyles.Top,
                Padding = new Padding(0, 6, 8, 0)
            };
            var field = rows[i].Field;
            field.Anchor = AnchorStyles.Left | AnchorStyles.Right | AnchorStyles.Top;
            if (field is TextBox box && box.Multiline)
                field.Dock = DockStyle.Fill;
            else
                field.Dock = DockStyle.Fill;
            layout.Controls.Add(label, 0, i);
            layout.Controls.Add(field, 1, i);
        }
        layout.RowStyles.Add(new RowStyle(SizeType.Percent, 100f));
        layout.RowCount = rows.Length + 1;
        return layout;
    }

    public static FlowLayoutPanel ButtonRow(params Control[] controls)
    {
        var row = new FlowLayoutPanel
        {
            AutoSize = true,
            Dock = DockStyle.Bottom,
            Padding = new Padding(0, 8, 0, 0),
            WrapContents = true
        };
        foreach (var c in controls)
        {
            if (c.Width < 80) c.Width = 120;
            row.Controls.Add(c);
        }
        return row;
    }
}

using System.Drawing;
using System.Windows.Forms;
using VUSR.SharePoint.Core;

namespace VUSR.SharePoint.App;

/// <summary>Placeholders and HTML tips. Click an item to insert it at the caret.</summary>
internal sealed class PlaceholderHelpList : UserControl
{
    private readonly ListView _list = new()
    {
        Dock = DockStyle.Fill,
        View = View.Details,
        FullRowSelect = true,
        HeaderStyle = ColumnHeaderStyle.Nonclickable,
        MultiSelect = false,
        HideSelection = false,
        BorderStyle = BorderStyle.FixedSingle
    };

    public event EventHandler<EmailPlaceholder>? InsertRequested;

    public PlaceholderHelpList(IEnumerable<EmailPlaceholder> placeholders)
    {
        Dock = DockStyle.Fill;
        MinimumSize = new Size(200, 80);
        _list.Columns.Add("Placeholder", 130);
        _list.Columns.Add("Meaning", 200);
        _list.SmallImageList = new ImageList { ImageSize = new Size(1, 20) };
        foreach (var item in placeholders)
        {
            var row = new ListViewItem(item.Token) { Tag = item, ToolTipText = item.Description };
            row.SubItems.Add(item.Description);
            _list.Items.Add(row);
        }
        foreach (var tip in EmailPlaceholders.HtmlTips)
        {
            var row = new ListViewItem(tip.Token) { Tag = tip, ToolTipText = tip.Description };
            row.SubItems.Add(tip.Description);
            _list.Items.Add(row);
        }
        _list.ShowItemToolTips = true;
        _list.ItemActivate += (_, _) => RaiseInsert();
        _list.MouseClick += (_, e) =>
        {
            if (e.Button == MouseButtons.Left)
                RaiseInsert();
        };
        var title = new Label
        {
            Dock = DockStyle.Top,
            AutoSize = true,
            Padding = new Padding(0, 0, 0, 2),
            Text = "Placeholders — click to insert at the cursor"
        };
        Controls.Add(_list);
        Controls.Add(title);
    }

    protected override void OnResize(EventArgs e)
    {
        base.OnResize(e);
        if (_list.Columns.Count < 2) return;
        var width = Math.Max(80, _list.ClientSize.Width - _list.Columns[0].Width - 8);
        _list.Columns[1].Width = width;
    }

    private void RaiseInsert()
    {
        if (_list.SelectedItems.Count == 0) return;
        if (_list.SelectedItems[0].Tag is EmailPlaceholder item)
            InsertRequested?.Invoke(this, item);
    }
}

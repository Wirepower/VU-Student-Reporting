using System.Drawing;
using System.Windows.Forms;
using VUSR.SharePoint.Core;

namespace VUSR.SharePoint.App;

internal static class OwnerEditors
{
    public static async Task ShowEmailSettingsAsync(IWin32Window owner, AppSession session)
    {
        var addresses = await EmailDirectory.LoadAddressesAsync(session.Store);
        using var form = NewForm("Email Settings", 560, 360);
        var admin = BoundBox(addresses.Admin);
        var apptrain = BoundBox(addresses.Apptrain);
        var trades = BoundBox(addresses.Trades);
        var layout = Grid(
            ("Admin", admin),
            ("Apptrain", apptrain),
            ("Trades", trades));
        var hint = new Label
        {
            AutoSize = true,
            MaximumSize = new Size(500, 0),
            Text = "These three SendTo rows (Admin, Apptrain and Trades) are used for notice routing. First set-up fills in the built-in addresses when the list is empty; you can edit them here. The signature image is stored separately in SAR_Assets (a local folder in test mode).",
            Dock = DockStyle.Top,
            Padding = new Padding(0, 0, 0, 8)
        };
        var save = UiTheme.PrimaryButton("Save addresses");
        save.Click += async (_, _) =>
        {
            await UpsertSendTo(session.Store, "Admin", admin.Text);
            await UpsertSendTo(session.Store, "Apptrain", apptrain.Text);
            await UpsertSendTo(session.Store, "Trades", trades.Text);
            MessageBox.Show(form, "Email addresses were saved.", "Email Settings", MessageBoxButtons.OK, MessageBoxIcon.Information);
        };
        var upload = UiTheme.SecondaryButton("Upload signature image");
        upload.Width = 200;
        upload.Click += async (_, _) => await UploadSignatureAsync(form, session);
        var buttons = Row(save, upload);
        form.Controls.Add(DockFill(layout, buttons));
        form.Controls.Add(hint);
        form.ShowDialog(owner);
    }

    public static async Task UploadSignatureAsync(IWin32Window owner, AppSession session)
    {
        using var dialog = new OpenFileDialog
        {
            Filter = "Image files|*.jpg;*.jpeg;*.png;*.gif;*.bmp|All files|*.*",
            Title = "Select a signature image"
        };
        if (dialog.ShowDialog(owner) != DialogResult.OK) return;
        var ext = Path.GetExtension(dialog.FileName);
        if (string.IsNullOrWhiteSpace(ext)) ext = ".jpg";
        try
        {
            var bytes = await File.ReadAllBytesAsync(dialog.FileName);
            var fileName = SharePointSchema.SignatureFilePrefix + ext;
            await session.Store.SaveLibraryFileAsync(SharePointSchema.AssetsLibrary, fileName, bytes);
            MessageBox.Show(owner, "The signature image was stored as " + fileName + " in SAR_Assets.", "Signature", MessageBoxButtons.OK, MessageBoxIcon.Information);
        }
        catch (Exception ex)
        {
            MessageBox.Show(owner, ex.Message, "Signature", MessageBoxButtons.OK, MessageBoxIcon.Warning);
        }
    }

    private static async Task UpsertSendTo(ISiteStore store, string sendTo, string address)
    {
        var items = await store.GetItemsAsync(SharePointSchema.EmailSettings);
        var row = items.FirstOrDefault(r => string.Equals(Text(r, "SendTo"), sendTo, StringComparison.OrdinalIgnoreCase));
        var fields = new Dictionary<string, object?> { ["Title"] = sendTo, ["SendTo"] = sendTo, ["EmailAddress"] = address.Trim() };
        if (row is not null && row.TryGetValue("ID", out var id) && id is not null)
            await store.UpdateItemFieldsAsync(SharePointSchema.EmailSettings, id, fields);
        else
            await store.AddItemsAsync(SharePointSchema.EmailSettings, new[] { fields });
    }

    private static async Task UpsertTemplate(ISiteStore store, string subject, string body, string help)
    {
        var items = await store.GetItemsAsync(SharePointSchema.EmailTemplates);
        var row = items.FirstOrDefault(r => string.Equals(Text(r, "EmailSubject"), subject, StringComparison.OrdinalIgnoreCase));
        var fields = new Dictionary<string, object?>
        {
            ["Title"] = subject,
            ["EmailSubject"] = subject,
            ["EmailBody"] = body,
            ["EmailHelp"] = help
        };
        if (row is not null && row.TryGetValue("ID", out var id) && id is not null)
            await store.UpdateItemFieldsAsync(SharePointSchema.EmailTemplates, id, fields);
        else
            await store.AddItemsAsync(SharePointSchema.EmailTemplates, new[] { fields });
    }

    private static async Task DeleteByKey(ISiteStore store, string list, string key, string value)
    {
        var items = await store.GetItemsAsync(list);
        var ids = items
            .Where(r => string.Equals(Text(r, key), value, StringComparison.OrdinalIgnoreCase))
            .Select(r => r.TryGetValue("ID", out var id) ? id : null)
            .Where(id => id is not null)
            .Cast<object>()
            .ToList();
        if (ids.Count > 0)
            await store.DeleteItemsAsync(list, ids);
    }

    private static string Text(IReadOnlyDictionary<string, object?> row, string key) =>
        row.TryGetValue(key, out var value) && value is not null ? value.ToString()?.Trim() ?? "" : "";

    private static Form NewForm(string title, int width, int height)
    {
        var form = new Form
        {
            Text = title,
            AutoScaleMode = AutoScaleMode.None,
            StartPosition = FormStartPosition.CenterParent,
            ClientSize = new Size(width, height),
            MinimumSize = new Size(Math.Min(width, 480), 300),
            AutoScroll = true
        };
        UiTheme.ApplyFormDefaults(form);
        form.Padding = new Padding(16);
        return form;
    }

    private static TextBox BoundBox(string text) => new()
    {
        Text = text,
        BorderStyle = BorderStyle.FixedSingle,
        Anchor = AnchorStyles.Left | AnchorStyles.Right
    };

    private static TableLayoutPanel Grid(params (string Label, Control Field)[] rows)
    {
        var layout = new TableLayoutPanel { AutoSize = true, ColumnCount = 2, Dock = DockStyle.Top, Padding = new Padding(0, 8, 0, 8) };
        layout.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 200));
        layout.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
        for (var i = 0; i < rows.Length; i++)
        {
            layout.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            layout.Controls.Add(new Label { Text = rows[i].Label, AutoSize = true, Padding = new Padding(0, 6, 8, 0) }, 0, i);
            layout.Controls.Add(rows[i].Field, 1, i);
        }
        return layout;
    }

    private static FlowLayoutPanel Row(params Control[] controls)
    {
        var row = new FlowLayoutPanel { AutoSize = true, Dock = DockStyle.Bottom, Padding = new Padding(0, 8, 0, 0) };
        foreach (var c in controls)
        {
            if (c.Width < 80) c.Width = 120;
            row.Controls.Add(c);
        }
        return row;
    }

    private static Panel DockFill(Control top, Control bottom)
    {
        var host = new Panel { Dock = DockStyle.Fill };
        bottom.Dock = DockStyle.Bottom;
        top.Dock = DockStyle.Fill;
        host.Controls.Add(top);
        host.Controls.Add(bottom);
        return host;
    }
}

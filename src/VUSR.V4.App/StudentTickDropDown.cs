using System.Drawing;
using System.Reflection;
using System.Windows.Forms;
using System.Windows.Forms.VisualStyles;
using VUSR.SharePoint.Core;

namespace VUSR.SharePoint.App;

/// <summary>
/// Combo-sized student list (689x29) with a stay-open ticked list popup.
/// Ticking a checkbox adds that student for bulk email. Clicking a name, or pressing
/// Enter, highlights that row and selects only that student, clearing any previous ticks.
/// Hover highlights each row in blue, like the original Student Reporting combo.
/// </summary>
internal sealed class StudentTickDropDown : Control
{
    private const int ArrowWidth = 19;
    private readonly StayOpenDropDown _drop = new();
    private readonly TickList _list = new();
    private readonly ToolStripControlHost _host;
    private StudentPickState _state = StudentPickState.Empty;
    private bool _suppress;
    private bool _ignoreNextOpen;
    private bool _inClick;
    private readonly StudentPickGate _gate = new();

    public event EventHandler<StudentPickChange>? PickChanged;

    public StudentPickState State => _state;

    /// <summary>4.0.0 Profiling attention (Frank, 6 Dec 2026 12:09pm): the text of each row in the open list. Teacher Home adds
    /// " (requires profiling attention)" for students on the saved list. The ticks, clicks, caption and order are unchanged.</summary>
    public Func<StudentListItem, string> ItemText { get; set; } = s => s.DisplayText;

    /// <summary>Re-reads <see cref="ItemText"/> (after the saved list loads) without changing the ticks or the picked student.</summary>
    public void RefreshItemText()
    {
        if (DroppedDown) FillList(reuseItems: false, moveSelection: false);
        Invalidate();
    }

    public bool DroppedDown => _drop.Visible;

    public StudentTickDropDown()
    {
        SetStyle(ControlStyles.OptimizedDoubleBuffer | ControlStyles.AllPaintingInWmPaint | ControlStyles.ResizeRedraw | ControlStyles.UserPaint | ControlStyles.Selectable, true);
        TabStop = true;
        BackColor = SystemColors.Window;
        ForeColor = SystemColors.WindowText;
        Size = new Size(689, 29);
        _list.IntegralHeight = false;
        _list.CheckOnClick = false;
        _list.BorderStyle = BorderStyle.None;
        _list.Font = Font;
        EnableDoubleBuffer(_list);
        _list.HandledMouseDown += OnListMouseDown;
        _list.HandledKeyDown += OnListKeyDown;
        _host = new ToolStripControlHost(_list)
        {
            AutoSize = false,
            Margin = Padding.Empty,
            Padding = Padding.Empty
        };
        _drop.Items.Add(_host);
        _drop.Closing += OnDropClosing;
        _drop.Closed += (_, _) => Invalidate();
    }

    public void SetState(StudentPickState state, bool refillIfOpen = true)
    {
        _state = state ?? StudentPickState.Empty;
        if (DroppedDown && refillIfOpen)
            FillList(reuseItems: SameStudents());
        Invalidate();
    }

    /// <summary>14 Dec 2026 (fixes): the closed width that shows the longest student's "ID - name - email" (and the picked caption) in full,
    /// with the border, the arrow and the text padding OnPaint uses, at the current font.</summary>
    public int WidthToShowAll()
    {
        var flags = TextFormatFlags.Left | TextFormatFlags.NoPrefix | TextFormatFlags.SingleLine | TextFormatFlags.NoPadding;
        var widest = TextRenderer.MeasureText(_state.Caption, Font, new Size(int.MaxValue, 0), flags).Width;
        foreach (var student in _state.Students)
            widest = Math.Max(widest, TextRenderer.MeasureText(student.DisplayText, Font, new Size(int.MaxValue, 0), flags).Width);
        return StudentDropWidth.ClosedWidth(widest, ArrowWidth, Font.Height);
    }

    public void CloseDrop()
    {
        if (_drop.Visible)
            _drop.Close();
    }

    protected override void OnFontChanged(EventArgs e)
    {
        base.OnFontChanged(e);
        _list.Font = Font;
        Invalidate();
    }

    protected override void OnPaint(PaintEventArgs e)
    {
        var g = e.Graphics;
        var bounds = ClientRectangle;
        g.Clear(Enabled ? SystemColors.Window : SystemColors.Control);
        ControlPaint.DrawBorder3D(g, bounds, Border3DStyle.Sunken);
        var inner = Rectangle.Inflate(bounds, -2, -2);
        var arrow = new Rectangle(inner.Right - ArrowWidth, inner.Y, ArrowWidth, inner.Height);
        var textBounds = new Rectangle(inner.X + 2, inner.Y, Math.Max(0, inner.Width - ArrowWidth - 4), inner.Height);
        var flags = TextFormatFlags.Left | TextFormatFlags.VerticalCenter | TextFormatFlags.EndEllipsis | TextFormatFlags.NoPrefix | TextFormatFlags.SingleLine;
        TextRenderer.DrawText(g, _state.Caption, Font, textBounds, Enabled ? ForeColor : SystemColors.GrayText, flags);
        var state = !Enabled ? ButtonState.Inactive : (DroppedDown ? ButtonState.Pushed : ButtonState.Normal);
        ControlPaint.DrawComboButton(g, arrow, state);
        if (Focused && ShowFocusCues)
            ControlPaint.DrawFocusRectangle(g, Rectangle.Inflate(textBounds, -1, -1));
    }

    protected override void OnMouseDown(MouseEventArgs e)
    {
        base.OnMouseDown(e);
        if (e.Button != MouseButtons.Left) return;
        Focus();
        if (_ignoreNextOpen)
        {
            _ignoreNextOpen = false;
            return;
        }
        if (DroppedDown)
            CloseDrop();
        else
            OpenDrop();
    }

    protected override void OnKeyDown(KeyEventArgs e)
    {
        base.OnKeyDown(e);
        if (e.KeyCode is Keys.Down or Keys.F4 || (e.Alt && e.KeyCode == Keys.Down))
        {
            if (!DroppedDown)
                OpenDrop();
            e.Handled = true;
        }
        else if (e.KeyCode == Keys.Escape && DroppedDown)
        {
            CloseDrop();
            e.Handled = true;
        }
    }

    protected override bool IsInputKey(Keys keyData)
    {
        var key = keyData & Keys.KeyCode;
        if (key is Keys.Down or Keys.Up or Keys.F4 or Keys.Escape)
            return true;
        return base.IsInputKey(keyData);
    }

    protected override void Dispose(bool disposing)
    {
        if (disposing)
        {
            _drop.Closing -= OnDropClosing;
            _drop.Dispose();
        }
        base.Dispose(disposing);
    }

    /// <summary>4.0.0 (6 Dec 3:05pm): the open list is as wide as its widest row (at the current Windows scaling), never narrower than the combo,
    /// never wider than the screen's working area. Worked out each time the list opens, so a new saved profiling list is included.</summary>
    private int DropWidth(bool scrollBar)
    {
        var flags = TextFormatFlags.Left | TextFormatFlags.NoPrefix | TextFormatFlags.SingleLine | TextFormatFlags.NoPadding;
        var widest = 0;
        foreach (var student in _state.Students)
            widest = Math.Max(widest, TextRenderer.MeasureText(ItemText(student), Font, new Size(int.MaxValue, 0), flags).Width);
        var wa = Screen.FromControl(this).WorkingArea;
        return StudentDropWidth.Width(StudentDropWidth.Needed(widest, scrollBar, SystemInformation.VerticalScrollBarWidth), Width, wa.Width - 8);
    }

    private void OpenDrop()
    {
        if (_state.Students.Count == 0 || !IsHandleCreated || !Visible) return;
        FillList(reuseItems: false);
        _list.Font = Font;   // 4.0.0 (6 Dec): follows Windows scaling both ways (smaller again after going back to 100%)
        _list.ItemHeight = Math.Min(255, Math.Max(18, _list.Font.Height + 6));
        var itemHeight = Math.Max(16, _list.ItemHeight);
        var count = Math.Max(1, _state.Students.Count);
        var maxHeight = Math.Max(itemHeight * 2, Screen.FromControl(this).WorkingArea.Height / 2);
        var height = Math.Min(itemHeight * count + 2, maxHeight);
        var width = DropWidth(itemHeight * count + 2 > height);
        _list.Size = new Size(width, height);
        _host.Size = _list.Size;
        var wa = Screen.FromControl(this).WorkingArea;
        _drop.Show(this, new Point(StudentDropWidth.Left(PointToScreen(Point.Empty).X, width, wa.Left, wa.Right), Height));
        _list.Focus();
        Invalidate();
    }

    private bool SameStudents()
    {
        if (_list.Items.Count != _state.Students.Count) return false;
        for (var i = 0; i < _state.Students.Count; i++)
        {
            if (!string.Equals(_list.Items[i]?.ToString(), ItemText(_state.Students[i]), StringComparison.Ordinal))
                return false;
        }
        return true;
    }

    private void FillList(bool reuseItems, bool moveSelection = true)
    {
        _suppress = true;
        var top = _list.Items.Count > 0 ? _list.TopIndex : 0;
        if (!reuseItems)
            _list.BeginUpdate();
        try
        {
            if (!reuseItems)
            {
                _list.Items.Clear();
                foreach (var student in _state.Students)
                    _list.Items.Add(ItemText(student), _state.CheckedIds.Contains(student.StudentId, StringComparer.OrdinalIgnoreCase));
            }
            else
            {
                // Only touch rows whose tick actually changed. Do not rebuild
                // the popup or BeginUpdate/EndUpdate the whole list on a click.
                for (var i = 0; i < _state.Students.Count && i < _list.Items.Count; i++)
                {
                    var should = _state.CheckedIds.Contains(_state.Students[i].StudentId, StringComparer.OrdinalIgnoreCase);
                    if (_list.GetItemChecked(i) != should)
                        _list.SetItemChecked(i, should);
                }
            }
            // A tick must not move the highlight. A name click or first fill must,
            // even while the mouse handler still has _inClick set.
            if (moveSelection)
                SyncSelection();
        }
        finally
        {
            if (!reuseItems)
                _list.EndUpdate();
            if (reuseItems && top >= 0 && _list.Items.Count > 0 && _list.TopIndex != top)
                _list.TopIndex = Math.Min(top, _list.Items.Count - 1);
            _suppress = false;
        }
    }

    private void SyncSelection()
    {
        var selected = -1;
        for (var i = 0; i < _state.Students.Count; i++)
        {
            if (string.Equals(_state.Students[i].StudentId, _state.FocusedId, StringComparison.OrdinalIgnoreCase))
            {
                selected = i;
                break;
            }
        }
        if (selected >= 0 && _list.SelectedIndex != selected)
            _list.SelectedIndex = selected;
        else if (selected < 0 && _list.Items.Count > 0 && _list.SelectedIndex < 0)
            _list.SelectedIndex = 0;
    }

    private void OnListMouseDown(object? sender, MouseEventArgs e)
    {
        if (_suppress || e.Button != MouseButtons.Left) return;
        var index = ResolveIndex(e.Location);
        if (index < 0) return;
        var id = _state.Students[index].StudentId;
        var rect = _list.GetItemRectangle(index);
        var x = e.X - rect.X;
        _inClick = true;
        try
        {
            if (StudentPickEvents.IsCheckBoxHit(x, Math.Max(_list.ItemHeight, rect.Height)))
                Apply(StudentPickEvents.TryTick(_state, id, _gate), moveHighlight: false);
            else
                Apply(StudentPickEvents.TryNameClick(_state, id, _gate), moveHighlight: true);
        }
        finally
        {
            _inClick = false;
        }
    }

    /// <summary>
    /// Prefer Y + TopIndex over IndexFromPoint. IndexFromPoint on a CheckedListBox
    /// hosted in a ToolStripDropDown, especially on the checkbox column or when
    /// scrolled, can return 0 (the first row) instead of the clicked row.
    /// </summary>
    private int ResolveIndex(Point client)
    {
        var index = StudentPickEvents.IndexFromY(client.Y, Math.Max(1, _list.ItemHeight), _list.TopIndex, _state.Students.Count, _list.ClientSize.Height);
        if (index < 0) return -1;
        try
        {
            var rect = _list.GetItemRectangle(index);
            rect.Inflate(0, 1);
            if (rect.Contains(client) || (client.Y >= rect.Top && client.Y < rect.Bottom))
                return index;
        }
        catch
        {
            return index;
        }
        return -1;
    }

    private void OnListKeyDown(object? sender, KeyEventArgs e)
    {
        if (e.KeyCode == Keys.Escape)
        {
            CloseDrop();
            e.Handled = true;
            e.SuppressKeyPress = true;
            return;
        }
        if (_suppress || _list.SelectedIndex < 0 || _list.SelectedIndex >= _state.Students.Count) return;
        var id = _state.Students[_list.SelectedIndex].StudentId;
        if (e.KeyCode == Keys.Space)
        {
            Apply(StudentPickEvents.TryTick(_state, id, _gate), moveHighlight: false);
            e.Handled = true;
            e.SuppressKeyPress = true;
        }
        else if (e.KeyCode is Keys.Enter or Keys.Return)
        {
            Apply(StudentPickEvents.TryNameClick(_state, id, _gate), moveHighlight: true);
            e.Handled = true;
            e.SuppressKeyPress = true;
        }
        else if (e.KeyCode is Keys.Up or Keys.Down)
        {
            // The list has already moved SelectedIndex. In single mode, that row
            // becomes the only student used. In bulk mode, arrows only move the
            // highlight until Enter or a name click clears the ticks.
            if (!_state.IsMulti)
                Apply(StudentPickEvents.TryNameClick(_state, id, _gate), moveHighlight: true);
            e.Handled = true;
            e.SuppressKeyPress = true;
        }
    }

    private void Apply(StudentPickChange? change, bool moveHighlight = false)
    {
        if (change is null) return;
        if (change.PreventedLastUntick && !change.RecipientsChanged && !change.FocusChanged)
        {
            FillList(reuseItems: true, moveSelection: false);
            return;
        }
        _state = change.State;
        FillList(reuseItems: true, moveSelection: moveHighlight && change.FocusChanged);
        Invalidate(); // caption only; the popup stays open and is not rebuilt
        PickChanged?.Invoke(this, change);
    }

    private bool PointerIsInsideListOrCombo()
    {
        var screen = Cursor.Position;
        if (IsHandleCreated && ClientRectangle.Contains(PointToClient(screen)))
            return true;
        if (_list.IsHandleCreated && _list.Visible && _list.ClientRectangle.Contains(_list.PointToClient(screen)))
            return true;
        if (_drop.IsHandleCreated && _drop.Visible && _drop.ClientRectangle.Contains(_drop.PointToClient(screen)))
            return true;
        return false;
    }

    private void OnDropClosing(object? sender, ToolStripDropDownClosingEventArgs e)
    {
        if (StayOpenDropPolicy.ShouldStayOpen(e.CloseReason.ToString(), PointerIsInsideListOrCombo()))
        {
            e.Cancel = true;
            return;
        }
        if (IsHandleCreated && ClientRectangle.Contains(PointToClient(Cursor.Position)))
            _ignoreNextOpen = true;
    }

    private static void EnableDoubleBuffer(Control control)
    {
        try
        {
            typeof(Control).GetProperty("DoubleBuffered", BindingFlags.Instance | BindingFlags.NonPublic)
                ?.SetValue(control, true);
        }
        catch
        {
            // Best-effort; the dropdown still uses WS_EX_COMPOSITED.
        }
    }

    private sealed class TickList : CheckedListBox
    {
        public event MouseEventHandler? HandledMouseDown;
        public event KeyEventHandler? HandledKeyDown;
        int _hotIndex = -1;

        public int HotIndex
        {
            get => _hotIndex;
            set
            {
                if (_hotIndex == value) return;
                var old = _hotIndex;
                _hotIndex = value;
                if (old >= 0 && old < Items.Count) Invalidate(GetItemRectangle(old));
                if (_hotIndex >= 0 && _hotIndex < Items.Count) Invalidate(GetItemRectangle(_hotIndex));
            }
        }

        public TickList()
        {
            SetStyle(ControlStyles.OptimizedDoubleBuffer | ControlStyles.ResizeRedraw, true);
            CheckOnClick = false;
            DrawMode = DrawMode.OwnerDrawFixed;
        }

        protected override void OnFontChanged(EventArgs e)
        {
            base.OnFontChanged(e);
            ItemHeight = Math.Max(18, Font.Height + 6);
        }

        protected override void OnMouseMove(MouseEventArgs e)
        {
            base.OnMouseMove(e);
            var index = IndexFromPoint(e.Location);
            if (index < 0)
            {
                var y = e.Y;
                var h = Math.Max(1, ItemHeight);
                if (y >= 0) index = TopIndex + y / h;
            }
            if (index < 0 || index >= Items.Count) HotIndex = -1;
            else HotIndex = index;
        }

        protected override void OnMouseLeave(EventArgs e)
        {
            base.OnMouseLeave(e);
            HotIndex = -1;
        }

        protected override void OnDrawItem(DrawItemEventArgs e)
        {
            if (e.Index < 0) return;
            var hovered = e.Index == _hotIndex;
            var selected = e.Index == SelectedIndex;
            var highlight = hovered || (selected && _hotIndex < 0);
            var back = highlight ? SystemColors.Highlight : SystemColors.Window;
            var fore = highlight ? SystemColors.HighlightText : SystemColors.WindowText;
            using (var brush = new SolidBrush(back))
                e.Graphics.FillRectangle(brush, e.Bounds);

            var box = 13;
            var pad = Math.Max(2, (e.Bounds.Height - box) / 2);
            var checkLoc = new Point(e.Bounds.X + 3, e.Bounds.Y + pad);
            var checkedItem = GetItemChecked(e.Index);
            // CheckBoxRenderer.IsSupported is not on the Windows ref pack this Linux box uses to publish, so RenderWithVisualStyles is the gate.
            if (Application.RenderWithVisualStyles)
            {
                CheckBoxRenderer.DrawCheckBox(e.Graphics, checkLoc,
                    checkedItem ? CheckBoxState.CheckedNormal : CheckBoxState.UncheckedNormal);
            }
            else
            {
                ControlPaint.DrawCheckBox(e.Graphics, new Rectangle(checkLoc, new Size(box, box)),
                    checkedItem ? ButtonState.Checked : ButtonState.Normal);
            }

            var textLeft = e.Bounds.X + 22;
            var textBounds = new Rectangle(textLeft, e.Bounds.Y, Math.Max(0, e.Bounds.Right - textLeft - 2), e.Bounds.Height);
            var text = Items[e.Index]?.ToString() ?? "";
            var flags = TextFormatFlags.Left | TextFormatFlags.VerticalCenter | TextFormatFlags.EndEllipsis | TextFormatFlags.NoPrefix | TextFormatFlags.SingleLine;
            // 4.0.0 Profiling attention: the marker is drawn in red after the student's text (dark red on the blue highlight stays readable as white).
            if (text.EndsWith(ProfilingAttention.TeacherMarker, StringComparison.Ordinal))
            {
                var head = text[..^ProfilingAttention.TeacherMarker.Length];
                TextRenderer.DrawText(e.Graphics, head, Font, textBounds, fore, flags);
                var w = TextRenderer.MeasureText(e.Graphics, head, Font, textBounds.Size, flags | TextFormatFlags.NoPadding).Width;
                var markBounds = new Rectangle(textBounds.X + w, textBounds.Y, Math.Max(0, textBounds.Width - w), textBounds.Height);
                var full = TextRenderer.MeasureText(e.Graphics, ProfilingAttention.TeacherMarker, Font, textBounds.Size, flags | TextFormatFlags.NoPadding).Width;
                // 6 Dec 3:05pm: when the row is still too long at the widest the list can be, the red tag is drawn at about 85% so it shows in full.
                if (StudentDropWidth.NeedsSmallMarker(w, full, textBounds.Width))
                {
                    using var small = new Font(Font.FontFamily, Font.Size * (float)StudentDropWidth.SmallMarkerScale, Font.Style, Font.Unit);
                    TextRenderer.DrawText(e.Graphics, ProfilingAttention.TeacherMarker, small, markBounds, highlight ? fore : Color.FromArgb(192, 0, 0), flags);
                }
                else
                    TextRenderer.DrawText(e.Graphics, ProfilingAttention.TeacherMarker, Font, markBounds, highlight ? fore : Color.FromArgb(192, 0, 0), flags);
            }
            else
                TextRenderer.DrawText(e.Graphics, text, Font, textBounds, fore, flags);
        }

        protected override void WndProc(ref Message m)
        {
            const int WmLButtonDown = 0x0201;
            const int WmLButtonUp = 0x0202;
            const int WmLButtonDblClk = 0x0203;
            // Do not let the native list process left clicks. Its LBN_SELCHANGE
            // handler toggles the already-selected row (often row 1) and can
            // also run after a close/reopen, which is what made every click
            // flip the first tick box.
            if (m.Msg is WmLButtonDown or WmLButtonDblClk)
            {
                var l = m.LParam.ToInt64();
                var x = unchecked((short)(l & 0xFFFF));
                var y = unchecked((short)((l >> 16) & 0xFFFF));
                var args = new MouseEventArgs(MouseButtons.Left, 1, x, y, 0);
                if (!Focused)
                    Focus();
                OnMouseDown(args);
                return;
            }
            if (m.Msg == WmLButtonUp)
                return;
            base.WndProc(ref m);
        }

        protected override void OnMouseDown(MouseEventArgs e)
        {
            if (e.Button == MouseButtons.Left)
            {
                HandledMouseDown?.Invoke(this, e);
                return;
            }
            base.OnMouseDown(e);
        }

        protected override void OnMouseUp(MouseEventArgs e)
        {
            if (e.Button == MouseButtons.Left) return;
            base.OnMouseUp(e);
        }

        protected override void OnClick(EventArgs e)
        {
            // Swallow the default CheckedListBox click so a tick is applied exactly once.
        }

        protected override void OnKeyDown(KeyEventArgs e)
        {
            if (e.KeyCode is Keys.Up or Keys.Down)
            {
                HotIndex = -1;
                var delta = e.KeyCode == Keys.Down ? 1 : -1;
                if (Items.Count > 0)
                {
                    var next = SelectedIndex < 0 ? 0 : Math.Clamp(SelectedIndex + delta, 0, Items.Count - 1);
                    if (SelectedIndex != next)
                        SelectedIndex = next;
                }
                HandledKeyDown?.Invoke(this, e);
                e.Handled = true;
                e.SuppressKeyPress = true;
                return;
            }
            if (e.KeyCode is Keys.Space or Keys.Enter or Keys.Return or Keys.Escape)
            {
                HotIndex = -1;
                HandledKeyDown?.Invoke(this, e);
                e.Handled = true;
                e.SuppressKeyPress = true;
                return;
            }
            base.OnKeyDown(e);
        }

        protected override CreateParams CreateParams
        {
            get
            {
                var cp = base.CreateParams;
                cp.ExStyle |= 0x02000000; // WS_EX_COMPOSITED
                return cp;
            }
        }
    }

    private sealed class StayOpenDropDown : ToolStripDropDown
    {
        public StayOpenDropDown()
        {
            AutoClose = true;
            Padding = Padding.Empty;
            Margin = Padding.Empty;
            DropShadowEnabled = true;
        }

        protected override void OnOpening(System.ComponentModel.CancelEventArgs e)
        {
            base.OnOpening(e);
        }

        protected override void OnClosing(ToolStripDropDownClosingEventArgs e)
        {
            // App-level handler decides Cancel using StayOpenDropPolicy.
            base.OnClosing(e);
        }

        protected override CreateParams CreateParams
        {
            get
            {
                var cp = base.CreateParams;
                cp.ExStyle |= 0x02000000;
                return cp;
            }
        }
    }
}

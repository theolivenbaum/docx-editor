using System;
using System.Collections.Generic;
using System.Threading.Tasks;
using Transpose;
using Tesserae;
using static Transpose.Core.dom;
using static Tesserae.UI;

namespace Tesserae.DocxEditor
{
    /// <summary>
    /// An <b>editable</b>, page-exact WYSIWYG DOCX editor as a Tesserae component, built on the
    /// <see href="https://github.com/theRealestAEP/wordinweb">WordInWeb</see> engine.
    ///
    /// Only the engine's <b>content rendering</b> and direct-manipulation affordances (caret,
    /// selection, drawing handles) are used. Every piece of chrome is Tesserae: the toolbar, the
    /// right-click menu (a Tesserae <see cref="ContextMenu"/>), the prompts the engine's object
    /// commands need (Tesserae <see cref="Dialog"/>s), and the bar shown for a selected image or
    /// shape. The engine's own DOM menus, floating toolbars and dialogs are suppressed.
    ///
    /// For a read-only surface use <see cref="DocxViewer"/>, which never constructs the editing
    /// layer at all.
    /// </summary>
    [Transpose.Name("docx.DocxEditor")]
    public class DocxEditor : IComponent
    {
        // Host element the page surface mounts into.
        private readonly HTMLElement _host;

        // The live `DocxEditorController` JS instance (null until mounted).
        private object _ctrl;

        // Configuration captured before the controller exists.
        private bool _showToolbar = true;
        private bool _showContextMenu = true;
        private string _initialText;
        private object _initialBuffer;

        private Action _onChange;
        private Action _onReady;

        private TextBlock _status;
        private HTMLElement _btnBold, _btnItalic, _btnUnderline;
        private HTMLElement _objectBarHost;
        private HTMLElement _rendered;

        /// <summary>Gets the underlying <c>DocxEditorController</c> JS instance (or <c>null</c> before mount).</summary>
        public object Controller => _ctrl;

        /// <summary>Initializes a new, empty editor that fills its parent.</summary>
        public DocxEditor()
        {
            _host = Div(Att("tss-docx-editor-host"));
            _host.style.flexGrow = "1";
            _host.style.minHeight = "0";
            _host.style.width = "100%";
            _host.style.position = "relative";
            DomObserver.WhenMounted(_host, OnMounted);
        }

        // ── Configuration (call before mount) ───────────────────────────────────────

        /// <summary>Hides the built-in Tesserae toolbar (shown by default).</summary>
        public DocxEditor NoToolbar() { _showToolbar = false; return this; }

        /// <summary>
        /// Disables the Tesserae right-click menu. The engine's own menu stays suppressed either
        /// way, so this leaves the document with no context menu at all.
        /// </summary>
        public DocxEditor NoContextMenu() { _showContextMenu = false; return this; }

        /// <summary>Seeds a new, empty document with a single line of <paramref name="text"/> on mount.</summary>
        public DocxEditor WithText(string text) { _initialText = text; return this; }

        /// <summary>Loads a DOCX file (an <c>ArrayBuffer</c>) on mount (or immediately if mounted).</summary>
        public DocxEditor WithDocx(object arrayBuffer)
        {
            if (_ctrl != null) Load(arrayBuffer);
            else _initialBuffer = arrayBuffer;
            return this;
        }

        /// <summary>Registers a callback invoked whenever the document changes.</summary>
        public DocxEditor OnChange(Action handler) { _onChange = handler; return this; }

        /// <summary>Registers a callback invoked once the editor has mounted and is ready.</summary>
        public DocxEditor OnReady(Action handler)
        {
            _onReady = handler;
            if (_ctrl != null) handler?.Invoke();
            return this;
        }

        // ── Document I/O ─────────────────────────────────────────────────────────────

        /// <summary>Loads a DOCX file (an <c>ArrayBuffer</c>) into the editor.</summary>
        public DocxEditor Load(object arrayBuffer, Action onLoaded = null)
        {
            if (_ctrl == null) { _initialBuffer = arrayBuffer; return this; }
            Action done = () => onLoaded?.Invoke();
            Script.Write(
                "{0}.loadBuffer({1}).then(function(){ {2}(); }).catch(function(e){ console.error('docx load failed', e); })",
                _ctrl, arrayBuffer, done);
            return this;
        }

        /// <summary>Starts a fresh document (optionally seeded with a line of text).</summary>
        public DocxEditor NewDocument(string text = null)
        {
            if (_ctrl == null) { _initialText = text; _initialBuffer = null; return this; }
            if (string.IsNullOrEmpty(text)) Script.Write("{0}.newDocument()", _ctrl);
            else Script.Write("{0}.newDocument({1})", _ctrl, text);
            return this;
        }

        /// <summary>Serializes the current document to DOCX bytes (an <c>ArrayBuffer</c>) via <paramref name="onSaved"/>.</summary>
        public DocxEditor Save(Action<object> onSaved)
        {
            if (_ctrl == null) return this;
            Action<object> cb = buf => onSaved?.Invoke(buf);
            Script.Write("{0}.saveBlob().then(function(b){ b.arrayBuffer().then(function(buf){ {1}(buf); }); }).catch(function(e){ console.error('docx save failed', e); })",
                _ctrl, cb);
            return this;
        }

        /// <summary>Serializes the current document and triggers a browser download as <paramref name="filename"/>.</summary>
        public DocxEditor Download(string filename = "document.docx")
        {
            if (_ctrl == null) return this;
            Script.Write(@"{0}.saveBlob().then(function(blob){
                var url = URL.createObjectURL(blob);
                var a = document.createElement('a');
                a.href = url; a.download = {1};
                document.body.appendChild(a); a.click(); document.body.removeChild(a);
                setTimeout(function(){ URL.revokeObjectURL(url); }, 1000);
            }).catch(function(e){ console.error('docx download failed', e); })", _ctrl, filename);
            return this;
        }

        /// <summary>Returns the plain-text content of the document (empty before mount).</summary>
        public string GetText() => _ctrl == null ? "" : Script.Write<string>("{0}.getText()", _ctrl);

        /// <summary>Returns the document word count (0 before mount).</summary>
        public int GetWordCount() => _ctrl == null ? 0 : Script.Write<int>("{0}.getWordCount()", _ctrl);

        /// <summary>Returns the number of laid-out pages (0 before mount).</summary>
        public int GetPageCount() => _ctrl == null ? 0 : Script.Write<int>("{0}.getPageCount()", _ctrl);

        // ── Formatting commands ───────────────────────────────────────────────────────

        public DocxEditor ToggleBold() { if (_ctrl != null) Script.Write("{0}.applyMark('bold')", _ctrl); return this; }
        public DocxEditor ToggleItalic() { if (_ctrl != null) Script.Write("{0}.applyMark('italic')", _ctrl); return this; }
        public DocxEditor ToggleUnderline() { if (_ctrl != null) Script.Write("{0}.applyMark('underline')", _ctrl); return this; }
        public DocxEditor Undo() { if (_ctrl != null) Script.Write("{0}.undo()", _ctrl); return this; }
        public DocxEditor Redo() { if (_ctrl != null) Script.Write("{0}.redo()", _ctrl); return this; }

        /// <summary>Sets paragraph alignment: <c>"left"</c>, <c>"center"</c>, <c>"right"</c>, or <c>"justify"</c>.</summary>
        public DocxEditor SetAlignment(string alignment) { if (_ctrl != null) Script.Write("{0}.setAlignment({1})", _ctrl, alignment); return this; }

        /// <summary>Turns the selected paragraphs into a bulleted or numbered list.</summary>
        public DocxEditor SetListType(string kind) { if (_ctrl != null) Script.Write("{0}.setListType({1})", _ctrl, kind); return this; }

        /// <summary>Applies a paragraph style by id (e.g. <c>"Heading1"</c>, <c>"Title"</c>, <c>"Normal"</c>).</summary>
        public DocxEditor ApplyStyle(string styleId) { if (_ctrl != null) Script.Write("{0}.applyStyle({1})", _ctrl, styleId); return this; }

        /// <summary>Sets the zoom factor (1.0 = 100%).</summary>
        public DocxEditor SetZoom(double zoom) { if (_ctrl != null) Script.Write("{0}.setZoom({1})", _ctrl, zoom); return this; }

        /// <summary>Whether a non-empty text selection exists.</summary>
        public bool HasSelection() => _ctrl != null && Script.Write<bool>("{0}.hasSelection()", _ctrl);

        /// <summary>Selects the whole document.</summary>
        public DocxEditor SelectAll() { if (_ctrl != null) Script.Write("{0}.selectAll()", _ctrl); return this; }

        // ── Mount / internals ──────────────────────────────────────────────────────────

        private void OnMounted()
        {
            try
            {
                var opts = Script.Write<object>("{}");

                Action onState = RefreshStatus;
                Action onChange = () => { _onChange?.Invoke(); };
                Script.Write("{0}.onStateChange = function(){ {1}(); }", opts, onState);
                Script.Write("{0}.onChange = function(){ {1}(); }", opts, onChange);

                // Right-click: the engine normalizes the selection and suppresses its own menu,
                // then hands us the coordinates so we can show a Tesserae ContextMenu.
                if (_showContextMenu)
                {
                    Action<double, double, bool> onMenu = ShowContextMenu;
                    Script.Write("{0}.onContextMenu = function(x, y, s){ {1}(x, y, s); }", opts, onMenu);
                }

                // A selected image/shape gets a Tesserae bar instead of the engine's own.
                Action<bool> onObject = ShowObjectBar;
                Script.Write("{0}.onObjectSelection = function(sel){ {1}(sel); }", opts, onObject);

                InstallPrompts(opts);

                _ctrl = Script.Write<object>("new globalThis.docxeditor.DocxEditorController({0}, {1})", _host, opts);

                if (_initialBuffer != null) Load(_initialBuffer);
                else NewDocument(_initialText);

                RefreshStatus();
                _onReady?.Invoke();

                DomObserver.WhenRemoved(_host, () =>
                {
                    if (_ctrl != null) { Script.Write("{0}.destroy()", _ctrl); _ctrl = null; }
                });
            }
            catch (Exception ex)
            {
                console.error("Tesserae.DocxEditor: failed to initialize editor", ex);
            }
        }

        /// <summary>
        /// Installs Tesserae dialogs as the engine's prompt providers, so the object commands
        /// (exact size, page position, rotation, alt text, fill, outline) ask through Tesserae
        /// instead of the engine's built-in DOM dialogs.
        /// </summary>
        private void InstallPrompts(object opts)
        {
            var prompts = Script.Write<object>("{}");

            Func<string, string, string, Task<string>> text = (title, label, value) => AskText(title, label, value);
            Func<string, string, string, double, double, Task<object>> pair =
                (title, firstLabel, secondLabel, first, second) => AskNumberPair(title, firstLabel, secondLabel, first, second);
            Func<string, string, bool, Task<string>> color = (title, value, allowNone) => AskColor(title, value, allowNone);
            Func<string, string, double, string, Task<object>> line =
                (title, c, width, style) => AskLineStyle(title, c, width, style);

            Script.Write("{0}.text = function(t, l, v){ return {1}(t, l, v); }", prompts, text);
            Script.Write("{0}.numberPair = function(t, fl, sl, f, s){ return {1}(t, fl, sl, f, s); }", prompts, pair);
            Script.Write("{0}.color = function(t, v, n){ return {1}(t, v, n); }", prompts, color);
            Script.Write("{0}.lineStyle = function(t, c, w, s){ return {1}(t, c, w, s); }", prompts, line);
            Script.Write("{0}.prompts = {1}", opts, prompts);
        }

        // ── Tesserae prompts ────────────────────────────────────────────────────────────

        private Task<string> AskText(string title, string label, string value)
        {
            var tcs = new TaskCompletionSource<string>();
            var box = TextBox(value ?? "").WS();
            Dialog dialog = null;
            dialog = Dialog(TextBlock(title))
                .Content(Stack().WS().Children(
                    string.IsNullOrEmpty(label) ? (IComponent)Empty() : TextBlock(label).Secondary(),
                    box))
                .Commands(
                    Button("OK").Primary().OnClick((_, __) => dialog.Hide(() => tcs.SetResult(box.Text))),
                    Button("Cancel").OnClick((_, __) => dialog.Hide(() => tcs.SetResult(null))));
            dialog.Show();
            return tcs.Task;
        }

        private Task<object> AskNumberPair(string title, string firstLabel, string secondLabel, double first, double second)
        {
            var tcs = new TaskCompletionSource<object>();
            var a = NumberPicker((int)Math.Round(first));
            var b = NumberPicker((int)Math.Round(second));
            Dialog dialog = null;
            dialog = Dialog(TextBlock(title))
                .Content(Stack().WS().Children(
                    Label(firstLabel).SetContent(a),
                    Label(secondLabel).SetContent(b)))
                .Commands(
                    Button("OK").Primary().OnClick((_, __) => dialog.Hide(() =>
                    {
                        var result = Script.Write<object>("{ first: {0}, second: {1} }", a.Value, b.Value);
                        tcs.SetResult(result);
                    })),
                    Button("Cancel").OnClick((_, __) => dialog.Hide(() => tcs.SetResult(null))));
            dialog.Show();
            return tcs.Task;
        }

        private Task<string> AskColor(string title, string value, bool allowNone)
        {
            var tcs = new TaskCompletionSource<string>();
            var picker = ColorPicker(string.IsNullOrEmpty(value) ? null : Color.FromString(value)).W(64.px()).H(40.px());
            var commands = new List<IComponent>();
            Dialog dialog = null;
            commands.Add(Button("OK").Primary().OnClick((_, __) => dialog.Hide(() => tcs.SetResult(picker.Text))));
            if (allowNone)
            {
                // `null` clears the color; `undefined` means "cancelled" to the engine.
                commands.Add(Button("None").OnClick((_, __) => dialog.Hide(() => tcs.SetResult(null))));
            }
            commands.Add(Button("Cancel").OnClick((_, __) => dialog.Hide(() =>
                tcs.SetResult(Script.Write<string>("undefined")))));
            dialog = Dialog(TextBlock(title))
                .Content(Stack().WS().Children(picker))
                .Commands(commands.ToArray());
            dialog.Show();
            return tcs.Task;
        }

        private Task<object> AskLineStyle(string title, string color, double width, string style)
        {
            var tcs = new TaskCompletionSource<object>();
            var picker = ColorPicker(string.IsNullOrEmpty(color) ? null : Color.FromString(color)).W(64.px()).H(40.px());
            var thickness = NumberPicker((int)Math.Round(width)).SetMin(0).SetMax(64);
            var current = string.IsNullOrEmpty(style) ? "solid" : style;
            var dashItems = new List<Dropdown.Item>();
            foreach (var name in new[] { "solid", "dashed", "dotted" })
            {
                var item = DropdownItem(name);
                if (name == current) item.Selected();
                dashItems.Add(item);
            }
            var dashes = Dropdown().Width(140.px()).Items(dashItems.ToArray());
            Dialog dialog = null;
            dialog = Dialog(TextBlock(title))
                .Content(Stack().WS().Children(
                    Label("Color").SetContent(picker),
                    Label("Width").SetContent(thickness),
                    Label("Style").SetContent(dashes)))
                .Commands(
                    Button("OK").Primary().OnClick((_, __) => dialog.Hide(() =>
                    {
                        var dash = dashes.SelectedText;
                        if (string.IsNullOrEmpty(dash)) dash = "solid";
                        tcs.SetResult(Script.Write<object>(
                            "{ color: {0}, width: {1}, style: {2} }", picker.Text, thickness.Value, dash));
                    })),
                    Button("Cancel").OnClick((_, __) => dialog.Hide(() => tcs.SetResult(null))));
            dialog.Show();
            return tcs.Task;
        }

        // ── Tesserae right-click menu (replaces the engine's own) ────────────────────────

        private void ShowContextMenu(double x, double y, bool hasSelection)
        {
            var menu = ContextMenu().Items(
                ContextMenuItem("Copy").Disabled(!hasSelection).OnClick(() => Script.Write("{0}.copySelection()", _ctrl)),
                ContextMenuItem("Cut").Disabled(!hasSelection).OnClick(() => Script.Write("{0}.cutSelection()", _ctrl)),
                ContextMenuItem("Paste").OnClick(() => Script.Write("{0}.pasteFromClipboard()", _ctrl)),
                ContextMenuItem().Divider(),
                ContextMenuItem("Bold").Disabled(!hasSelection).OnClick(() => ToggleBold()),
                ContextMenuItem("Italic").Disabled(!hasSelection).OnClick(() => ToggleItalic()),
                ContextMenuItem("Underline").Disabled(!hasSelection).OnClick(() => ToggleUnderline()),
                ContextMenuItem().Divider(),
                ContextMenuItem("Link…").Disabled(!hasSelection).OnClick(() => PromptForLink()),
                ContextMenuItem("Bulleted list").OnClick(() => SetListType("bullet")),
                ContextMenuItem("Numbered list").OnClick(() => SetListType("number")),
                ContextMenuItem().Divider(),
                ContextMenuItem("Align left").OnClick(() => SetAlignment("left")),
                ContextMenuItem("Center").OnClick(() => SetAlignment("center")),
                ContextMenuItem("Align right").OnClick(() => SetAlignment("right")),
                ContextMenuItem("Justify").OnClick(() => SetAlignment("justify")),
                ContextMenuItem().Divider(),
                ContextMenuItem("Select all").OnClick(() => SelectAll())
            );
            menu.ShowAt((int)x, (int)y, 210);
        }

        private void PromptForLink()
        {
            AskText("Link", "Address", "").ContinueWith(t =>
            {
                var url = t.Result;
                if (url == null) return;
                Script.Write("{0}.setSelectionLink({1})", _ctrl, url);
            });
        }

        // ── Tesserae bar for a selected image / shape (replaces the engine's own) ─────────

        private void ShowObjectBar(bool selected)
        {
            if (_objectBarHost != null)
            {
                _objectBarHost.remove();
                _objectBarHost = null;
            }
            if (!selected || _ctrl == null) return;

            var kind = Script.Write<string>("{0}.getSelectedObjectKind()", _ctrl);
            Action<string> run = command => Script.Write("{0}.runObjectCommand({1})", _ctrl, command);

            var items = new List<IComponent>
            {
                Button("Inline").SetTitle("Wrap: inline with text").OnClick(() => run("wrapInline")),
                Button("Wrap").SetTitle("Wrap: square").OnClick(() => run("wrapSquare")),
                Button("Top+Bottom").SetTitle("Wrap: top and bottom").OnClick(() => run("wrapTopAndBottom")),
                Button("In front").SetTitle("Wrap: in front of text").OnClick(() => run("wrapFront")),
                Button("Behind").SetTitle("Wrap: behind text").OnClick(() => run("wrapBehind")),
                Button(UIcons.Expand).SetTitle("Exact size").OnClick(() => run("size")),
                Button(UIcons.Paragraph).SetTitle("Exact page position").OnClick(() => run("position")),
            };
            if (kind == "shape" || kind == "line" || kind == "image" || kind == "model3d")
                items.Add(Button(UIcons.RotateRight).SetTitle("Rotation").OnClick(() => run("rotate")));
            if (kind == "image" || kind == "model3d")
                items.Add(Button(UIcons.Text).SetTitle("Alternative text").OnClick(() => run("altText")));
            if (kind == "shape" || kind == "smartArt")
                items.Add(Button(UIcons.Palette).SetTitle("Fill").OnClick(() => run("fill")));
            if (kind == "shape")
                items.Add(Button(UIcons.BorderOuter).SetTitle("Outline").OnClick(() => run("outline")));
            if (kind == "line")
                items.Add(Button(UIcons.BorderOuter).SetTitle("Line style").OnClick(() => run("lineStyle")));

            _objectBarHost = Div(Att("tss-docx-object-bar"));
            _objectBarHost.style.position = "absolute";
            _objectBarHost.style.left = "8px";
            _objectBarHost.style.top = "8px";
            _objectBarHost.style.zIndex = "40";
            _objectBarHost.appendChild(
                HStack().AlignItemsCenter().Wrap().Gap(2.px()).Children(items.ToArray()).Render());
            _host.appendChild(_objectBarHost);
        }

        // ── Toolbar ─────────────────────────────────────────────────────────────────────

        private IComponent BuildToolbar()
        {
            var style = Dropdown().Width(150.px()).Items(
                DropdownItem("Normal").Selected().OnSelected(_ => ApplyStyle("Normal")),
                DropdownItem("Title").OnSelected(_ => ApplyStyle("Title")),
                DropdownItem("Heading 1").OnSelected(_ => ApplyStyle("Heading1")),
                DropdownItem("Heading 2").OnSelected(_ => ApplyStyle("Heading2")),
                DropdownItem("Heading 3").OnSelected(_ => ApplyStyle("Heading3"))
            );

            _status = TextBlock("0 words · 0 pages").Secondary();

            var bold = Button(UIcons.Bold).SetTitle("Bold (Ctrl+B)").OnClick(() => ToggleBold());
            var italic = Button(UIcons.Italic).SetTitle("Italic (Ctrl+I)").OnClick(() => ToggleItalic());
            var underline = Button(UIcons.Underline).SetTitle("Underline (Ctrl+U)").OnClick(() => ToggleUnderline());
            _btnBold = bold.Render();
            _btnItalic = italic.Render();
            _btnUnderline = underline.Render();

            return HStack().AlignItemsCenter().WS().Wrap().Gap(4.px()).Children(
                bold, italic, underline,
                Divider(),
                // Tesserae's icon set has no right-align glyph, so the alignment group uses
                // text labels throughout rather than mixing icons with one odd label out.
                Button("Left").SetTitle("Align left (Ctrl+L)").OnClick(() => SetAlignment("left")),
                Button("Center").SetTitle("Center (Ctrl+E)").OnClick(() => SetAlignment("center")),
                Button("Right").SetTitle("Align right (Ctrl+R)").OnClick(() => SetAlignment("right")),
                Button("Justify").SetTitle("Justify (Ctrl+J)").OnClick(() => SetAlignment("justify")),
                Divider(),
                Button(UIcons.List).SetTitle("Bulleted list").OnClick(() => SetListType("bullet")),
                Button(UIcons.ListDropdown).SetTitle("Numbered list").OnClick(() => SetListType("number")),
                Divider(),
                style,
                Divider(),
                Button(UIcons.Undo).SetTitle("Undo (Ctrl+Z)").OnClick(() => Undo()),
                Button(UIcons.Redo).SetTitle("Redo (Ctrl+Y)").OnClick(() => Redo()),
                _status
            ).Padding(8.px());
        }

        private static IComponent Divider()
        {
            var d = Div(Att());
            d.style.width = "1px";
            d.style.alignSelf = "stretch";
            d.style.background = "rgba(0,0,0,0.15)";
            d.style.margin = "0 4px";
            return Raw(d);
        }

        private void RefreshStatus()
        {
            if (_ctrl == null) return;
            SetActive(_btnBold, Script.Write<bool>("{0}.isBold()", _ctrl));
            SetActive(_btnItalic, Script.Write<bool>("{0}.isItalic()", _ctrl));
            SetActive(_btnUnderline, Script.Write<bool>("{0}.isUnderline()", _ctrl));
            if (_status != null)
            {
                var words = Script.Write<int>("{0}.getWordCount()", _ctrl);
                var pages = Script.Write<int>("{0}.getPageCount()", _ctrl);
                _status.Text = $"{words} words · {pages} pages";
            }
        }

        private static void SetActive(HTMLElement el, bool active)
        {
            if (el == null) return;
            if (active) el.classList.add("tss-tb-on");
            else el.classList.remove("tss-tb-on");
        }

        /// <summary>Renders the component's root element.</summary>
        public HTMLElement Render()
        {
            if (_rendered != null) return _rendered;
            var children = new List<IComponent>();
            if (_showToolbar) children.Add(BuildToolbar());
            children.Add(Raw(_host).Grow());
            _rendered = Stack().S().Children(children.ToArray()).Render();
            return _rendered;
        }
    }
}

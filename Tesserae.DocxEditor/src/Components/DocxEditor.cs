using System;
using System.Collections.Generic;
using Transpose;
using Tesserae;
using static Transpose.Core.dom;
using static Tesserae.UI;

namespace Tesserae.DocxEditor
{
    /// <summary>
    /// A Tesserae component that embeds a high-fidelity, page-exact WYSIWYG DOCX viewer/editor
    /// built on the framework-agnostic core of
    /// <see href="https://github.com/theRealestAEP/wordinweb">WordInWeb</see> — with
    /// <b>no JavaScript UI framework</b> (no React/Vue). WordInWeb parses OOXML into a typed model,
    /// runs a layout engine that paginates like Microsoft Word, and paints each page as
    /// absolutely-positioned DOM. The engine + a vanilla controller are bundled with this package
    /// as ONE self-contained browser-global script (<c>window.docxeditor</c>) and embedded via
    /// <c>tps.json</c>, so there is no preload step.
    ///
    /// The toolbar is composed entirely from Tesserae components. The controller is created lazily
    /// once the component is mounted into the DOM.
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
        private bool _readOnly = false;
        private string _initialText;   // seed an empty doc with a line of text
        private object _initialBuffer; // ArrayBuffer to load on mount

        private Action _onChange;
        private Action _onReady;

        private TextBlock _status;
        private HTMLElement _btnBold, _btnItalic, _btnUnderline;
        private HTMLElement _rendered;

        /// <summary>Gets the underlying <c>DocxEditorController</c> JS instance (or <c>null</c> before mount).</summary>
        public object Controller => _ctrl;

        /// <summary>Initializes a new, empty viewer/editor that fills its parent.</summary>
        public DocxEditor()
        {
            _host = Div(Att("tss-docx-editor-host"));
            _host.style.flexGrow = "1";
            _host.style.minHeight = "0";
            _host.style.width = "100%";
            DomObserver.WhenMounted(_host, OnMounted);
        }

        // ── Configuration (call before mount) ───────────────────────────────────────

        /// <summary>Hides the built-in Tesserae toolbar (on by default).</summary>
        public DocxEditor NoToolbar() { _showToolbar = false; return this; }

        /// <summary>Makes the component read-only (a pure viewer).</summary>
        public DocxEditor ReadOnly(bool readOnly = true)
        {
            _readOnly = readOnly;
            if (_ctrl != null) Script.Write("{0}.setReadOnly({1})", _ctrl, readOnly);
            return this;
        }

        /// <summary>Seeds a new, empty document with a single line of <paramref name="text"/> on mount.</summary>
        public DocxEditor WithText(string text) { _initialText = text; return this; }

        /// <summary>Loads a DOCX file (an <c>ArrayBuffer</c>) on mount (or immediately if already mounted).</summary>
        public DocxEditor WithDocx(object arrayBuffer)
        {
            if (_ctrl != null) Load(arrayBuffer);
            else _initialBuffer = arrayBuffer;
            return this;
        }

        /// <summary>Registers a callback invoked whenever the rendered document changes.</summary>
        public DocxEditor OnChange(Action handler) { _onChange = handler; return this; }

        /// <summary>Registers a callback invoked once the component has mounted and is ready.</summary>
        public DocxEditor OnReady(Action handler)
        {
            _onReady = handler;
            if (_ctrl != null) handler?.Invoke();
            return this;
        }

        // ── Document I/O ─────────────────────────────────────────────────────────────

        /// <summary>Loads a DOCX file (an <c>ArrayBuffer</c>) into the component.</summary>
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

        /// <summary>Applies a paragraph style by id (e.g. <c>"Heading1"</c>, <c>"Title"</c>, <c>"Normal"</c>).</summary>
        public DocxEditor ApplyStyle(string styleId) { if (_ctrl != null) Script.Write("{0}.applyStyle({1})", _ctrl, styleId); return this; }

        /// <summary>Sets the zoom factor (1.0 = 100%).</summary>
        public DocxEditor SetZoom(double zoom) { if (_ctrl != null) Script.Write("{0}.setZoom({1})", _ctrl, zoom); return this; }

        // ── Mount / internals ──────────────────────────────────────────────────────────

        private void OnMounted()
        {
            try
            {
                var opts = Script.Write<object>("{}");
                if (_readOnly) Script.Write("{0}.readOnly = true", opts);

                Action onState = RefreshStatus;
                Action onChange = () => { _onChange?.Invoke(); };
                Script.Write("{0}.onStateChange = function(){ {1}(); }", opts, onState);
                Script.Write("{0}.onChange = function(){ {1}(); }", opts, onChange);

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
                console.error("Tesserae.DocxEditor: failed to initialize component", ex);
            }
        }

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

            var bold = Button("B").SetTitle("Bold (Ctrl+B)").OnClick(() => ToggleBold());
            var italic = Button("I").SetTitle("Italic (Ctrl+I)").OnClick(() => ToggleItalic());
            var underline = Button("U").SetTitle("Underline (Ctrl+U)").OnClick(() => ToggleUnderline());
            _btnBold = bold.Render();
            _btnItalic = italic.Render();
            _btnUnderline = underline.Render();

            return VStack().WS().Children(
                HStack().AlignItems(ItemAlign.Center).WS().Wrap().Children(
                    bold, italic, underline,
                    Divider(),
                    Button("Left").OnClick(() => SetAlignment("left")),
                    Button("Center").OnClick(() => SetAlignment("center")),
                    Button("Right").OnClick(() => SetAlignment("right")),
                    Button("Justify").OnClick(() => SetAlignment("justify")),
                    Divider(),
                    style,
                    Divider(),
                    Button("Undo").OnClick(() => Undo()),
                    Button("Redo").OnClick(() => Redo()),
                    _status
                )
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

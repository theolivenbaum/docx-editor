using System;
using System.Collections.Generic;
using Transpose;
using Tesserae;
using static Transpose.Core.dom;
using static Tesserae.UI;

namespace Tesserae.DocxEditor
{
    /// <summary>
    /// A <b>read-only</b>, page-exact DOCX viewer as a Tesserae component. It uses only the
    /// content-rendering half of the <see href="https://github.com/theRealestAEP/wordinweb">WordInWeb</see>
    /// engine — OOXML parse, Word-parity layout/pagination, page paint — and never constructs the
    /// editing layer, so no caret, no selection handling and none of the engine's own UI chrome
    /// exists on the page.
    ///
    /// The optional toolbar (zoom and page navigation) is composed entirely from Tesserae
    /// components. For an editable surface use <see cref="DocxEditor"/> instead.
    /// </summary>
    [Transpose.Name("docx.DocxViewer")]
    public class DocxViewer : IComponent
    {
        // Host element the page surface mounts into.
        private readonly HTMLElement _host;

        // The live `DocxViewerController` JS instance (null until mounted).
        private object _ctrl;

        // Configuration captured before the controller exists.
        private bool _showToolbar = true;
        private object _initialBuffer;
        private double _initialZoom = 1.0;

        private Action _onChange;
        private Action _onReady;

        private TextBlock _status;
        private HTMLElement _rendered;

        /// <summary>Gets the underlying <c>DocxViewerController</c> JS instance (or <c>null</c> before mount).</summary>
        public object Controller => _ctrl;

        /// <summary>Initializes a new, empty viewer that fills its parent.</summary>
        public DocxViewer()
        {
            _host = Div(Att("tss-docx-viewer-host"));
            _host.style.flexGrow = "1";
            _host.style.minHeight = "0";
            _host.style.width = "100%";
            DomObserver.WhenMounted(_host, OnMounted);
        }

        // ── Configuration (call before mount) ───────────────────────────────────────

        /// <summary>Hides the built-in Tesserae zoom/page toolbar (shown by default).</summary>
        public DocxViewer NoToolbar() { _showToolbar = false; return this; }

        /// <summary>Loads a DOCX file (an <c>ArrayBuffer</c>) on mount (or immediately if mounted).</summary>
        public DocxViewer WithDocx(object arrayBuffer)
        {
            if (_ctrl != null) Load(arrayBuffer);
            else _initialBuffer = arrayBuffer;
            return this;
        }

        /// <summary>Sets the initial zoom factor (1.0 = 100%).</summary>
        public DocxViewer WithZoom(double zoom) { _initialZoom = zoom; return this; }

        /// <summary>Registers a callback invoked whenever the rendered document changes.</summary>
        public DocxViewer OnChange(Action handler) { _onChange = handler; return this; }

        /// <summary>Registers a callback invoked once the viewer has mounted and is ready.</summary>
        public DocxViewer OnReady(Action handler)
        {
            _onReady = handler;
            if (_ctrl != null) handler?.Invoke();
            return this;
        }

        // ── Document I/O ─────────────────────────────────────────────────────────────

        /// <summary>Loads a DOCX file (an <c>ArrayBuffer</c>) into the viewer.</summary>
        public DocxViewer Load(object arrayBuffer, Action onLoaded = null)
        {
            if (_ctrl == null) { _initialBuffer = arrayBuffer; return this; }
            Action done = () => { RefreshStatus(); onLoaded?.Invoke(); };
            Script.Write(
                "{0}.loadBuffer({1}).then(function(){ {2}(); }).catch(function(e){ console.error('docx load failed', e); })",
                _ctrl, arrayBuffer, done);
            return this;
        }

        /// <summary>Serializes the shown document to DOCX bytes (an <c>ArrayBuffer</c>) via <paramref name="onSaved"/>.</summary>
        public DocxViewer Save(Action<object> onSaved)
        {
            if (_ctrl == null) return this;
            Action<object> cb = buf => onSaved?.Invoke(buf);
            Script.Write("{0}.saveBlob().then(function(b){ b.arrayBuffer().then(function(buf){ {1}(buf); }); }).catch(function(e){ console.error('docx save failed', e); })",
                _ctrl, cb);
            return this;
        }

        /// <summary>Downloads the shown document as <paramref name="filename"/>.</summary>
        public DocxViewer Download(string filename = "document.docx")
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

        // ── View ──────────────────────────────────────────────────────────────────────

        /// <summary>Sets the zoom factor (1.0 = 100%).</summary>
        public DocxViewer SetZoom(double zoom)
        {
            if (_ctrl == null) { _initialZoom = zoom; return this; }
            Script.Write("{0}.setZoom({1})", _ctrl, zoom);
            RefreshStatus();
            return this;
        }

        /// <summary>Returns the current zoom factor.</summary>
        public double GetZoom() => _ctrl == null ? _initialZoom : Script.Write<double>("{0}.getZoom()", _ctrl);

        /// <summary>Scrolls so that the 1-based <paramref name="page"/> is at the top.</summary>
        public DocxViewer ScrollToPage(int page)
        {
            if (_ctrl != null) Script.Write("{0}.scrollToPage({1})", _ctrl, page);
            return this;
        }

        /// <summary>Returns the 1-based index of the page currently in view.</summary>
        public int GetCurrentPage() => _ctrl == null ? 0 : Script.Write<int>("{0}.getCurrentPage()", _ctrl);

        // ── Mount / internals ──────────────────────────────────────────────────────────

        private void OnMounted()
        {
            try
            {
                var opts = Script.Write<object>("{}");
                Script.Write("{0}.zoom = {1}", opts, _initialZoom);

                Action onChange = () => { RefreshStatus(); _onChange?.Invoke(); };
                Script.Write("{0}.onChange = function(){ {1}(); }", opts, onChange);

                _ctrl = Script.Write<object>("new globalThis.docxeditor.DocxViewerController({0}, {1})", _host, opts);

                if (_initialBuffer != null) Load(_initialBuffer);
                else Script.Write("{0}.newDocument()", _ctrl);

                RefreshStatus();
                _onReady?.Invoke();

                DomObserver.WhenRemoved(_host, () =>
                {
                    if (_ctrl != null) { Script.Write("{0}.destroy()", _ctrl); _ctrl = null; }
                });
            }
            catch (Exception ex)
            {
                console.error("Tesserae.DocxEditor: failed to initialize viewer", ex);
            }
        }

        private IComponent BuildToolbar()
        {
            _status = TextBlock("0 pages").Secondary();

            return HStack().AlignItemsCenter().WS().Wrap().Gap(4.px()).Children(
                Button(UIcons.ZoomOut).SetTitle("Zoom out").OnClick(() => SetZoom(Math.Max(0.25, GetZoom() - 0.1))),
                Button(UIcons.ZoomIn).SetTitle("Zoom in").OnClick(() => SetZoom(Math.Min(4.0, GetZoom() + 0.1))),
                Button("100%").SetTitle("Reset zoom").OnClick(() => SetZoom(1.0)),
                Button(UIcons.AngleUp).SetTitle("Previous page").OnClick(() => ScrollToPage(Math.Max(1, GetCurrentPage() - 1))),
                Button(UIcons.AngleDown).SetTitle("Next page").OnClick(() => ScrollToPage(Math.Min(GetPageCount(), GetCurrentPage() + 1))),
                _status
            ).Padding(8.px());
        }

        private void RefreshStatus()
        {
            if (_ctrl == null || _status == null) return;
            var pages = Script.Write<int>("{0}.getPageCount()", _ctrl);
            var zoom = (int)Math.Round(Script.Write<double>("{0}.getZoom()", _ctrl) * 100);
            _status.Text = $"{pages} pages · {zoom}%";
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

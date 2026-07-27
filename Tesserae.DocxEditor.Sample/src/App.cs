using System;
using System.Collections.Generic;
using Transpose;
using Tesserae;
using Tesserae.DocxEditor;
using static Transpose.Core.dom;
using static Tesserae.UI;

namespace Tesserae.DocxEditor.Sample
{
    /// <summary>
    /// Demo of Tesserae.DocxEditor's three faces:
    ///   • <see cref="DocxEditor"/> — the editable, page-exact WYSIWYG surface. All of its chrome
    ///     is Tesserae: toolbar, right-click menu, prompts and the selected-image bar.
    ///   • <see cref="DocxViewer"/> — the read-only surface. The editing layer is never built, so
    ///     the document is inert; the toolbar is just zoom and page navigation.
    ///   • <see cref="DocxDocument"/> — the headless, no-DOM document API.
    ///
    /// Switching to the Viewer tab hands it the editor's current bytes, so you can see the same
    /// document rendered by the read-only path.
    /// </summary>
    internal static class App
    {
        private static TextBlock _status;
        private static DocxEditor _editor;
        private static DocxViewer _viewer;

        private static void Main()
        {
            document.body.style.overflow = "hidden";

            _status = TextBlock("Right-click the document for the Tesserae menu, or start typing.").Secondary();

            _editor = DOCX.Editor()
                .WithText("Welcome to the Tesserae DOCX editor. This is a page-exact WYSIWYG editor built in pure JavaScript (no React/Vue) and driven from C#. Every toolbar, menu and dialog you see is a Tesserae component — only the page rendering comes from the engine. Select some text and try Bold, or right-click for the context menu.")
                .OnReady(() => _status.Text = "Ready.")
                .OnChange(() => _status.Text = $"{_editor.GetWordCount()} words · {_editor.GetPageCount()} pages");

            _viewer = DOCX.Viewer();

            var pivot = Pivot()
                .Pivot("edit", PivotTitle("Edit", UIcons.Pencil), () => _editor, cached: true)
                .Pivot("view", PivotTitle("View", UIcons.Eye), () => _viewer, cached: true);

            // Hand the editor's current bytes to the read-only viewer when View is opened.
            pivot.OnNavigate((_, __) =>
            {
                if (pivot.SelectedTab != "view") return;
                _editor.Save(buffer => _viewer.Load(buffer, () =>
                    _status.Text = $"Read-only view — {_viewer.GetPageCount()} pages"));
            });

            var appbar = HStack().AlignItemsCenter().WS().Wrap().Gap(4.px()).Children(
                TextBlock("Tesserae.DocxEditor").Bold(),
                Button("New").SetTitle("Start a new empty document").OnClick(() =>
                {
                    _editor.NewDocument();
                    _status.Text = "Started a new document.";
                }),
                Button("Open .docx…").SetIcon(UIcons.FolderOpen).SetTitle("Open a .docx file from disk").OnClick(OpenFile),
                Button("Download .docx").SetIcon(UIcons.Download).SetTitle("Save the current document to disk").OnClick(() =>
                {
                    _editor.Download("document.docx");
                    _status.Text = "Downloaded document.docx";
                }),
                Button("Headless demo").SetTitle("Build, inspect and download a document with no UI").OnClick(HeadlessDemo),
                _status
            ).Padding(8.px());

            var layout = Stack().S().Children(
                appbar,
                pivot.Grow()
            );

            document.body.appendChild(layout.Render());
        }

        /// <summary>Opens a native file picker, reads the chosen .docx and loads it into the editor.</summary>
        private static void OpenFile()
        {
            Action<object> onBuf = buffer =>
            {
                _editor.Load(buffer, () => _status.Text = $"Loaded .docx — {_editor.GetWordCount()} words · {_editor.GetPageCount()} pages");
            };

            // Use a transient <input type=file> + File.arrayBuffer() to obtain an ArrayBuffer,
            // then hand it back to C#. (Done in JS to avoid framework-specific DOM-typing here.)
            Script.Write(@"(function(cb){
                var input = document.createElement('input');
                input.type = 'file';
                input.accept = '.docx,application/vnd.openxmlformats-officedocument.wordprocessingml.document';
                input.onchange = function(){
                    var f = input.files && input.files[0];
                    if (!f) return;
                    f.arrayBuffer().then(function(buf){ cb(buf); });
                };
                input.click();
            })({0})", onBuf);
        }

        /// <summary>Demonstrates the headless <see cref="DocxDocument"/> API (no visual editor).</summary>
        private static void HeadlessDemo()
        {
            var doc = DOCX.NewDocument("Invoice for {customer}, dated {date}. Total: {amount}.");
            var variables = doc.GetVariables();

            doc.SetVariable("customer", "Curiosity GmbH")
               .SetVariable("date", "2026-07-27")
               .SetVariable("amount", "1,234.00 EUR");

            doc.ApplyVariablesAsync().ContinueWith(_ =>
            {
                _status.Text = $"Headless: {variables.Length} variables [{string.Join(", ", variables)}] → \"{doc.GetText()}\" — downloading headless-demo.docx";
                doc.Download("headless-demo.docx");
            });
        }
    }
}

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
    /// Demo of the <see cref="DocxEditor"/> Tesserae.DocxEditor component: a high-fidelity,
    /// page-exact DOCX viewer/editor (Word-parity layout &amp; pagination, no JS UI framework) with a
    /// Tesserae-built toolbar, file open / download / read-only toggle, plus a small showcase of the
    /// headless <see cref="DocxDocument"/> API.
    /// </summary>
    internal static class App
    {
        private static TextBlock _status;
        private static DocxEditor _editor;
        private static bool _readOnly;

        private static void Main()
        {
            document.body.style.overflow = "hidden";

            _status = TextBlock("Open a .docx to see Word-parity pagination — or start typing.").Secondary();

            _editor = DOCX.Editor()
                .WithText("Welcome to the Tesserae DOCX editor. This is a page-exact WYSIWYG editor built in pure JavaScript (no React/Vue) and driven from C#. Select some text and try Bold, headings and alignment in the toolbar above — then open or download a .docx file.")
                .OnReady(() => _status.Text = "Ready.")
                .OnChange(() => _status.Text = $"{_editor.GetWordCount()} words · {_editor.GetPageCount()} pages");

            var appbar = HStack().AlignItems(ItemAlign.Center).WS().Wrap().Children(
                TextBlock("Tesserae.DocxEditor").Bold(),
                Button("New").SetTitle("Start a new empty document").OnClick(() =>
                {
                    _editor.NewDocument();
                    _status.Text = "Started a new document.";
                }),
                Button("Open .docx…").SetTitle("Open a .docx file from disk").OnClick(OpenFile),
                Button("Download .docx").SetTitle("Save the current document to disk").OnClick(() =>
                {
                    _editor.Download("document.docx");
                    _status.Text = "Downloaded document.docx";
                }),
                Button("Toggle read-only").OnClick(() =>
                {
                    _readOnly = !_readOnly;
                    _editor.ReadOnly(_readOnly);
                    _status.Text = _readOnly ? "Read-only (viewer)." : "Editing mode.";
                }),
                Button("Headless demo").SetTitle("Build, inspect and download a document with no UI").OnClick(HeadlessDemo),
                _status
            ).Padding(8.px());

            var layout = Stack().S().Children(
                appbar,
                _editor.Grow()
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

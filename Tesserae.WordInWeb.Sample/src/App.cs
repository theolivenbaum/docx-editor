using System;
using H5;
using Tesserae;
using Tesserae.WordInWeb;
using static H5.Core.dom;
using static Tesserae.UI;

namespace Tesserae.WordInWeb.Sample
{
    /// <summary>
    /// Demo of the <see cref="WordInWebEditor"/> component: a high-fidelity, page-exact DOCX
    /// viewer/editor (Word-parity layout &amp; pagination, no JS UI framework) with a Tesserae-built
    /// toolbar and file open / download / read-only toggle.
    /// </summary>
    internal static class App
    {
        private static TextBlock _status;
        private static WordInWebEditor _editor;
        private static bool _readOnly;

        private static void Main()
        {
            document.body.style.overflow = "hidden";

            _status = TextBlock("Open a .docx to see Word-parity pagination — or start typing.").Secondary();

            _editor = WORD.Editor()
                .OnReady(() => _status.Text = "Ready.")
                .OnChange(() => _status.Text = $"{_editor.GetWordCount()} words · {_editor.GetPageCount()} pages");

            var appbar = HStack().AlignItems(ItemAlign.Center).WS().Wrap().Children(
                TextBlock("Tesserae.WordInWeb").Bold(),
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
    }
}

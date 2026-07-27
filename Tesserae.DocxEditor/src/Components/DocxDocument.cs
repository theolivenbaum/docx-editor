using System;
using System.Collections.Generic;
using System.Threading.Tasks;
using Transpose;
using static Transpose.Core.dom;

namespace Tesserae.DocxEditor
{
    /// <summary>
    /// A C# wrapper around the <b>headless</b> (no-DOM) WordInWeb document API
    /// (the JavaScript <c>DocxHeadless</c>) — for reading, editing and saving DOCX
    /// documents without any visual editor. The underlying engine is bundled with
    /// this package as <c>window.docxeditor</c>.
    ///
    /// Editing methods mutate the underlying model and return <c>this</c>, so calls
    /// chain naturally from C#.
    /// </summary>
    [Transpose.Name("docx.DocxDocument")]
    public sealed class DocxDocument
    {
        // The live JS DocxHeadless instance.
        private readonly object _doc;

        internal DocxDocument(object doc) { _doc = doc; }

        /// <summary>The underlying JS <c>DocxHeadless</c> instance for advanced use.</summary>
        public object Handle => _doc;

        // ── Construction ───────────────────────────────────────────────────────────

        /// <summary>Creates a new headless document (optionally seeded with a line of text).</summary>
        public static DocxDocument New(string text = null)
        {
            var doc = string.IsNullOrEmpty(text)
                ? Script.Write<object>("globalThis.docxeditor.DocxHeadless.newDocument()")
                : Script.Write<object>("globalThis.docxeditor.DocxHeadless.newDocument({0})", text);
            return new DocxDocument(doc);
        }

        /// <summary>Loads a DOCX file (an <c>ArrayBuffer</c>) into a headless document.</summary>
        public static Task<DocxDocument> LoadAsync(object arrayBuffer)
        {
            var tcs = new TaskCompletionSource<DocxDocument>();
            try
            {
                var doc = Script.Write<object>("globalThis.docxeditor.DocxHeadless.fromBuffer({0})", arrayBuffer);
                tcs.SetResult(new DocxDocument(doc));
            }
            catch (Exception e)
            {
                tcs.SetException(new Exception("Failed to load DOCX"));
                console.error("docx load failed", e);
            }
            return tcs.Task;
        }

        // ── Reading ────────────────────────────────────────────────────────────────

        /// <summary>The plain-text content of the document.</summary>
        public string GetText() => Script.Write<string>("{0}.getText()", _doc);

        /// <summary>Word count.</summary>
        public int GetWordCount() => Script.Write<int>("{0}.getWordCount()", _doc);

        /// <summary>Character count (including whitespace by default).</summary>
        public int GetCharacterCount(bool includeSpaces = true) => Script.Write<int>("{0}.getCharacterCount({1})", _doc, includeSpaces);

        /// <summary>Number of paragraphs (including those inside table cells).</summary>
        public int GetParagraphCount() => Script.Write<int>("{0}.getParagraphCount()", _doc);

        /// <summary>Number of tables (including nested tables).</summary>
        public int GetTableCount() => Script.Write<int>("{0}.getTableCount()", _doc);

        /// <summary>Number of laid-out pages (approximate off-screen, canvas-accurate in the browser).</summary>
        public int GetPageCount() => Script.Write<int>("{0}.getPageCount()", _doc);

        /// <summary>Detected <c>{name}</c> template variable names (without the surrounding braces).</summary>
        public string[] GetVariables() => Script.Write<string[]>("{0}.getVariables()", _doc);

        // ── Editing (mutates the model, returns this) ───────────────────────────────

        /// <summary>Replaces every occurrence of <paramref name="find"/> with <paramref name="replacement"/>.</summary>
        public DocxDocument ReplaceText(string find, string replacement, bool matchCase = true)
        {
            Script.Write("{0}.replaceText({1}, {2}, {3})", _doc, find, replacement, matchCase);
            return this;
        }

        /// <summary>Queues a single <c>{name}</c> template substitution (applied by <see cref="ApplyVariablesAsync"/>).</summary>
        public DocxDocument SetVariable(string name, string value)
        {
            Script.Write("{0}.setVariable({1}, {2})", _doc, name, value);
            return this;
        }

        /// <summary>Applies <c>{name}</c> template substitutions (queued and/or supplied) in place.</summary>
        public Task<DocxDocument> ApplyVariablesAsync(Dictionary<string, string> variables = null)
        {
            var tcs = new TaskCompletionSource<DocxDocument>();
            try
            {
                Script.Write("{0}.applyVariables({1})", _doc, ToJsObject(variables));
                tcs.SetResult(this);
            }
            catch (Exception e)
            {
                tcs.SetException(new Exception("Failed to apply variables"));
                console.error("docx applyVariables failed", e);
            }
            return tcs.Task;
        }

        // ── Export ────────────────────────────────────────────────────────────────

        /// <summary>Serializes the document to DOCX bytes (an <c>ArrayBuffer</c>-like <c>Uint8Array</c>).</summary>
        public Task<object> ToBytesAsync()
        {
            var tcs = new TaskCompletionSource<object>();
            try
            {
                var bytes = Script.Write<object>("{0}.saveBytes()", _doc);
                tcs.SetResult(bytes);
            }
            catch (Exception e)
            {
                tcs.SetException(new Exception("Failed to serialize DOCX"));
                console.error("docx serialize failed", e);
            }
            return tcs.Task;
        }

        /// <summary>Serializes the document and triggers a browser download as <paramref name="filename"/>.</summary>
        public void Download(string filename = "document.docx")
        {
            Script.Write(@"(function(doc, name){
                var blob = doc.saveBlob();
                var url = URL.createObjectURL(blob);
                var a = document.createElement('a');
                a.href = url; a.download = name;
                document.body.appendChild(a); a.click(); document.body.removeChild(a);
                setTimeout(function(){ URL.revokeObjectURL(url); }, 1000);
            })({0}, {1})", _doc, filename);
        }

        // ── Internals ───────────────────────────────────────────────────────────────

        private static object ToJsObject(Dictionary<string, string> map)
        {
            var o = Script.Write<object>("{}");
            if (map != null)
            {
                foreach (var kv in map) Script.Write("{0}[{1}] = {2}", o, kv.Key, kv.Value);
            }
            return o;
        }
    }
}

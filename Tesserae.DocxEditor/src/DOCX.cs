using System.Threading.Tasks;

namespace Tesserae.DocxEditor
{
    /// <summary>
    /// Static entry point / factory for Tesserae.DocxEditor, mirroring Tesserae's <c>UI</c> class.
    /// Use <see cref="Viewer()"/> for the read-only, page-exact viewer, <see cref="Editor()"/> for
    /// the editable WYSIWYG component, or the document helpers for the headless (programmatic) API.
    /// </summary>
    public static class DOCX
    {
        /// <summary>Creates a new, empty editable <see cref="DocxEditor"/> component.</summary>
        public static DocxEditor Editor() => new DocxEditor();

        /// <summary>Creates an editable <see cref="DocxEditor"/> seeded with a line of text.</summary>
        public static DocxEditor Editor(string text) => new DocxEditor().WithText(text);

        /// <summary>
        /// Creates a read-only, page-exact <see cref="DocxViewer"/>. The editing layer is never
        /// constructed, so the document is inert — no caret, no selection editing.
        /// </summary>
        public static DocxViewer Viewer() => new DocxViewer();

        /// <summary>Creates a read-only <see cref="DocxViewer"/> showing a DOCX <c>ArrayBuffer</c>.</summary>
        public static DocxViewer Viewer(object arrayBuffer) => new DocxViewer().WithDocx(arrayBuffer);

        /// <summary>Creates a new headless document (optionally seeded with a line of text).</summary>
        public static DocxDocument NewDocument(string text = null) => DocxDocument.New(text);

        /// <summary>Loads a DOCX file (an <c>ArrayBuffer</c>) into a headless document.</summary>
        public static Task<DocxDocument> LoadAsync(object arrayBuffer) => DocxDocument.LoadAsync(arrayBuffer);
    }
}

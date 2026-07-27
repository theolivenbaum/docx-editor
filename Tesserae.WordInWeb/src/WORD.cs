namespace Tesserae.WordInWeb
{
    /// <summary>
    /// Static entry point / factory for Tesserae.WordInWeb, mirroring Tesserae's <c>UI</c> class
    /// (and <c>DOCX</c> in Tesserae.DocxEditor). Use <see cref="Editor()"/> for the interactive
    /// page-exact editor, or <see cref="Viewer()"/> for a read-only viewer.
    /// </summary>
    public static class WORD
    {
        /// <summary>Creates a new, empty WordInWeb editor component.</summary>
        public static WordInWebEditor Editor() => new WordInWebEditor();

        /// <summary>Creates a read-only WordInWeb viewer (no toolbar).</summary>
        public static WordInWebEditor Viewer() => new WordInWebEditor().ReadOnly().NoToolbar();

        /// <summary>Creates a read-only viewer seeded with a DOCX <c>ArrayBuffer</c>.</summary>
        public static WordInWebEditor Viewer(object arrayBuffer) => Viewer().WithDocx(arrayBuffer);
    }
}

using System;
using System.Text.Json;
using System.Text.Json.Serialization;
using Word = NetOffice.WordApi;

namespace WordxMonaco
{
    /// <summary>
    /// Mediates between the Monaco editor (running in WebView2) and the Word
    /// document. Handles caret-enters-block detection, opening the editor with
    /// the block's code, and writing edited code back into the document.
    /// </summary>
    internal class Bridge
    {
        private readonly Word.Application _word;
        private readonly MonacoPaneControl _pane;
        private readonly Action _showPane;
        private readonly BlockRenderer _renderer;

        private string _activeBlockId;   // block currently loaded in the editor

        private static readonly JsonSerializerOptions JsonOpts = new JsonSerializerOptions
        {
            PropertyNameCaseInsensitive = true,
            DefaultIgnoreCondition = JsonIgnoreCondition.WhenWritingNull
        };

        public Bridge(Word.Application word, MonacoPaneControl pane, Action showPane)
        {
            _word = word;
            _pane = pane;
            _showPane = showPane;
            _renderer = new BlockRenderer();
        }

        // ----- Word -> editor --------------------------------------------

        /// <summary>Open the editor when the caret moves into a Monaco block.</summary>
        public void OnSelectionChanged(Word.Selection sel)
        {
            if (sel == null) return;

            Word.ContentControl cc = TryGetMonacoControl(sel);
            if (cc == null) return;

            string blockId = BlockMeta.IdFromTag(cc.Tag);
            if (blockId == null || blockId == _activeBlockId) return;

            var meta = BlockMeta.FromTitle(cc.Title);
            _activeBlockId = blockId;

            LoadIntoEditor(blockId, cc.Range.Text, meta.Language, meta.Theme);
            _showPane?.Invoke();
        }

        /// <summary>Insert a fresh, empty code block at the caret and open it.</summary>
        public void InsertNewBlock(string language = "typescript", string theme = "dark")
        {
            try
            {
                var sel = _word.Selection;
                string id = Guid.NewGuid().ToString("N").Substring(0, 8);
                _renderer.InsertBlock(_word.ActiveDocument, sel, id, language, theme,
                                      "// type your code here", null);
                _activeBlockId = id;
                LoadIntoEditor(id, "// type your code here", language, theme);
                _showPane?.Invoke();
            }
            catch (Exception ex)
            {
                Log.Error("InsertNewBlock failed", ex);
            }
        }

        private void LoadIntoEditor(string blockId, string code, string language, string theme)
        {
            var msg = new OutMessage
            {
                Type = "load",
                BlockId = blockId,
                Code = code,
                Language = language,
                Theme = theme
            };
            _pane.PostToEditor(JsonSerializer.Serialize(msg, JsonOpts));
        }

        // ----- editor -> Word --------------------------------------------

        public void OnEditorMessage(string json)
        {
            try
            {
                var msg = JsonSerializer.Deserialize<InMessage>(json, JsonOpts);
                if (msg == null) return;

                switch (msg.Type)
                {
                    case "save":
                        SaveBlock(msg);
                        break;
                    case "cancel":
                        _showPane?.Invoke(); // no-op placeholder; pane stays
                        break;
                }
            }
            catch (Exception ex)
            {
                Log.Error("OnEditorMessage failed: " + json, ex);
            }
        }

        private void SaveBlock(InMessage msg)
        {
            var cc = FindControlById(msg.BlockId);
            if (cc == null)
            {
                Log.Error("SaveBlock: block not found " + msg.BlockId);
                return;
            }
            _renderer.UpdateBlock(_word.ActiveDocument, cc, msg.Language, msg.Theme,
                                  msg.Code, msg.Segments);
        }

        // ----- helpers ----------------------------------------------------

        private Word.ContentControl TryGetMonacoControl(Word.Selection sel)
        {
            try
            {
                var cc = sel.Range.ParentContentControl;
                if (cc != null && BlockMeta.IsMonaco(cc.Tag)) return cc;
            }
            catch { /* ignore */ }
            return null;
        }

        private Word.ContentControl FindControlById(string blockId)
        {
            try
            {
                var doc = _word.ActiveDocument;
                foreach (Word.ContentControl cc in doc.ContentControls)
                {
                    if (BlockMeta.IdFromTag(cc.Tag) == blockId) return cc;
                }
            }
            catch (Exception ex)
            {
                Log.Error("FindControlById failed", ex);
            }
            return null;
        }

        // ----- message DTOs ----------------------------------------------

        private class OutMessage
        {
            [JsonPropertyName("type")] public string Type { get; set; }
            [JsonPropertyName("blockId")] public string BlockId { get; set; }
            [JsonPropertyName("code")] public string Code { get; set; }
            [JsonPropertyName("language")] public string Language { get; set; }
            [JsonPropertyName("theme")] public string Theme { get; set; }
        }

        private class InMessage
        {
            [JsonPropertyName("type")] public string Type { get; set; }
            [JsonPropertyName("blockId")] public string BlockId { get; set; }
            [JsonPropertyName("code")] public string Code { get; set; }
            [JsonPropertyName("language")] public string Language { get; set; }
            [JsonPropertyName("theme")] public string Theme { get; set; }
            [JsonPropertyName("segments")] public Segment[] Segments { get; set; }
        }
    }

    /// <summary>A colored run of code: character offset, length and hex color.</summary>
    internal class Segment
    {
        [JsonPropertyName("start")] public int Start { get; set; }
        [JsonPropertyName("length")] public int Length { get; set; }
        [JsonPropertyName("color")] public string Color { get; set; }
    }

    /// <summary>Encodes/decodes the metadata stored on a block's content control.</summary>
    internal static class BlockMeta
    {
        public const string TagPrefix = "monaco-";

        public static bool IsMonaco(string tag) =>
            !string.IsNullOrEmpty(tag) && tag.StartsWith(TagPrefix, StringComparison.Ordinal);

        public static string IdFromTag(string tag) =>
            IsMonaco(tag) ? tag.Substring(TagPrefix.Length) : null;

        public static string Tag(string id) => TagPrefix + id;

        // Title format: "monaco|{language}|{theme}"
        public static string Title(string language, string theme) =>
            $"monaco|{language}|{theme}";

        public static (string Language, string Theme) FromTitle(string title)
        {
            if (!string.IsNullOrEmpty(title))
            {
                var parts = title.Split('|');
                if (parts.Length >= 3) return (parts[1], parts[2]);
            }
            return ("plaintext", "dark");
        }
    }
}

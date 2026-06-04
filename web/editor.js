/* Word x Monaco — editor front-end (runs inside WebView2, fully offline). */
(function () {
    "use strict";

    var host = window.chrome && window.chrome.webview;

    // Languages offered in the toolbar dropdown.
    var LANGUAGES = [
        "plaintext", "typescript", "javascript", "json", "html", "css",
        "python", "csharp", "java", "cpp", "go", "rust", "sql", "xml",
        "yaml", "markdown", "shell", "php", "ruby", "kotlin"
    ];

    // VSCode "Dark+" token colors. Keyed by the leading token scope. A null
    // value means "leave as default foreground" (keeps the doc runs minimal).
    var COLORS = {
        comment:   "#6A9955",
        string:    "#ce9178",
        keyword:   "#569cd6",
        number:    "#b5cea8",
        regexp:    "#d16969",
        type:      "#4ec9b0",
        "function":"#dcdcaa",
        tag:       "#569cd6",
        attribute: "#9cdcfe",
        namespace: "#4ec9b0",
        annotation:"#dcdcaa",
        constant:  "#4fc1ff",
        delimiter: null,
        identifier:null,
        operator:  null,
        white:     null,
        "":        null
    };

    var editor = null;
    var currentBlockId = null;

    // Configure the AMD loader for the local Monaco copy.
    require.config({ paths: { vs: "monaco/vs" } });

    // Monaco 0.55's min build is AMD on the main thread but expects ESM web
    // workers, which can't be loaded from this AMD bundle. Syntax highlighting
    // (Monarch tokenization) runs on the main thread and does NOT need a worker,
    // so we hand Monaco a harmless stub worker. This disables the worker-backed
    // language services (rich IntelliSense / built-in formatters for TS, JSON,
    // CSS, HTML) but keeps highlighting and editing fully functional offline.
    self.MonacoEnvironment = {
        getWorker: function () {
            var stub = "self.onmessage=function(){};";
            return new Worker(
                "data:text/javascript;charset=utf-8," + encodeURIComponent(stub));
        }
    };

    require(["vs/editor/editor.main"], function () {
        populateLanguages();

        editor = monaco.editor.create(document.getElementById("editor"), {
            value: "",
            language: "plaintext",
            theme: "vs-dark",
            automaticLayout: true,
            fontFamily: "Cascadia Code, Consolas, monospace",
            fontSize: 13,
            minimap: { enabled: false },
            scrollBeyondLastLine: false,
            tabSize: 2
        });

        wireToolbar();

        // Tell the host we're ready to receive a "load" message.
        if (host) host.postMessage("editor-ready");
    });

    // ----- host <-> editor messaging ---------------------------------------

    if (host) {
        host.addEventListener("message", function (e) {
            var msg = e.data;
            if (!msg || typeof msg !== "object") return;
            if (msg.type === "load") onLoad(msg);
        });
    }

    function onLoad(msg) {
        currentBlockId = msg.blockId;
        var language = msg.language || "plaintext";
        var theme = msg.theme || "dark";

        document.getElementById("language").value =
            LANGUAGES.indexOf(language) >= 0 ? language : "plaintext";
        document.getElementById("theme").value = theme;

        monaco.editor.setTheme(theme === "light" ? "vs" : "vs-dark");

        var model = monaco.editor.createModel(msg.code || "", language);
        var old = editor.getModel();
        editor.setModel(model);
        if (old) old.dispose();
    }

    function save() {
        if (!host) return;
        var code = editor.getValue();
        var language = document.getElementById("language").value;
        var theme = document.getElementById("theme").value;
        host.postMessage({
            type: "save",
            blockId: currentBlockId,
            code: code,
            language: language,
            theme: theme,
            segments: computeSegments(code, language)
        });
    }

    // ----- token coloring for the Word document ----------------------------

    // Produces [{start, length, color}] where offsets are character positions
    // in the code with lines joined by a single break char — matching how the
    // C# renderer lays the snippet out in the document.
    function computeSegments(code, language) {
        var lines = code.replace(/\r\n/g, "\n").replace(/\r/g, "\n").split("\n");
        var perLine;
        try {
            perLine = monaco.editor.tokenize(lines.join("\n"), language);
        } catch (err) {
            return [];
        }

        var segs = [];
        var base = 0;
        for (var i = 0; i < lines.length; i++) {
            var line = lines[i];
            var toks = perLine[i] || [];
            for (var t = 0; t < toks.length; t++) {
                var startCol = toks[t].offset;
                var endCol = (t + 1 < toks.length) ? toks[t + 1].offset : line.length;
                var len = endCol - startCol;
                if (len <= 0) continue;
                var color = colorFor(toks[t].type);
                if (!color) continue;
                segs.push({ start: base + startCol, length: len, color: color });
            }
            base += line.length + 1; // +1 for the line break joining lines
        }
        return segs;
    }

    function colorFor(type) {
        var scope = (type || "").split(".")[0];
        return Object.prototype.hasOwnProperty.call(COLORS, scope) ? COLORS[scope] : null;
    }

    // ----- toolbar ----------------------------------------------------------

    function populateLanguages() {
        var sel = document.getElementById("language");
        LANGUAGES.forEach(function (lang) {
            var opt = document.createElement("option");
            opt.value = lang;
            opt.textContent = lang;
            sel.appendChild(opt);
        });
    }

    function wireToolbar() {
        document.getElementById("language").addEventListener("change", function (e) {
            monaco.editor.setModelLanguage(editor.getModel(), e.target.value);
        });
        document.getElementById("theme").addEventListener("change", function (e) {
            monaco.editor.setTheme(e.target.value === "light" ? "vs" : "vs-dark");
        });
        document.getElementById("format").addEventListener("click", function () {
            var action = editor.getAction("editor.action.formatDocument");
            if (action) action.run();
        });
        document.getElementById("save").addEventListener("click", save);

        // Ctrl+S saves.
        editor.addCommand(monaco.KeyMod.CtrlCmd | monaco.KeyCode.KeyS, save);
    }
})();

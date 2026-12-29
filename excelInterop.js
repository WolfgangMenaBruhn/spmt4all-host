window.excelInterop = {
    isReady: false,
    host: null,
    skipped: false,

    isOfficeEnvironment() {
        if (window.location.href.includes("_host_Info")) {
            return true;
        }

        try {
            if (window.sessionStorage.getItem("hostInfoValue")) {
                return true;
            }
        } catch {
            // sessionStorage can throw in a sandboxed frame
        }

        if (window.location.pathname.toLowerCase().includes("/dialog/")) {
            return true;
        }

        return false;
    },

    /**
     * True when this WASM instance runs inside an Office dialog (messageParent available)
     * or the URL is a /dialog/ route (browser preview of Main).
     */
    isDialogContext() {
        try {
            if (typeof Office !== "undefined"
                && Office.context
                && Office.context.ui
                && typeof Office.context.ui.messageParent === "function") {
                return true;
            }
        } catch {
            // Office.context can throw before ready.
        }

        return window.location.pathname.toLowerCase().includes("/dialog/");
    },

    start() {
        this._nativePushState = window.history.pushState.bind(window.history);
        this._nativeReplaceState = window.history.replaceState.bind(window.history);

        if (!this.isOfficeEnvironment()) {
            this.skipped = true;
            this.isReady = false;
            this.host = null;
            return;
        }

        window.Office = window.Office || {};
        if (typeof window.Office.initialize !== "function") {
            window.Office.initialize = function () { };
        }

        const officeBase = "https://appsforoffice.microsoft.com/lib/1/hosted/";
        const afterOfficeJs = () => {
            try {
                Office.initialize = Office.initialize || function () { };
            } catch {
                // Office may still be constructing its namespace.
            }

            Office.onReady((info) => {
                this.host = info.host ? String(info.host) : null;
                this.isReady = true;
                this._startBlazorIfPending();
            });
        };

        const loadOfficeJs = () => this._loadScript(officeBase + "office.js")
            .then(afterOfficeJs)
            .catch(() => {
                this.isReady = false;
                this.host = null;
                this._startBlazorIfPending();
            });

        this._loadScript(officeBase + "de-de/office_strings.js")
            .catch(() => {})
            .then(loadOfficeJs);
    },

    startBlazor() {
        const begin = () => {
            if (this._blazorStarted || typeof Blazor === "undefined") {
                return;
            }

            this._blazorStarted = true;
            Promise.resolve(Blazor.start({ applicationCulture: "de-DE" })).catch((error) => {
                console.error("SPMT4all: Blazor.start failed", error);
            });
        };

        if (this.skipped || this.isReady) {
            begin();
            return;
        }

        this._pendingBlazorStart = begin;
        window.setTimeout(() => this._startBlazorIfPending(), 15000);
    },

    _startBlazorIfPending() {
        if (typeof this._pendingBlazorStart === "function") {
            const begin = this._pendingBlazorStart;
            this._pendingBlazorStart = null;
            begin();
        }
    },

    _loadScript(src) {
        return new Promise((resolve, reject) => {
            const script = document.createElement("script");
            script.src = src;
            script.async = false;
            script.onload = () => resolve();
            script.onerror = () => reject(new Error("Failed to load " + src));
            document.head.appendChild(script);
        });
    },

    async waitForHost(timeoutMs = 8000) {
        if (this.skipped) {
            return null;
        }

        const start = Date.now();
        while (!this.isReady && Date.now() - start < timeoutMs) {
            await new Promise((resolve) => setTimeout(resolve, 50));
        }

        return this.host;
    },

    /**
     * Excel display language (e.g. "de-DE"), or null outside Office. Date display follows this culture.
     */
    getDisplayLanguage() {
        try {
            return (typeof Office !== "undefined" && Office.context && Office.context.displayLanguage) || null;
        } catch {
            return null;
        }
    },

    getStatus() {
        return {
            ok: this.isReady && this.host === "Excel",
            host: this.host,
            skipped: this.skipped
        };
    },

    /**
     * Updates the task-pane URL for in-pane Blazor routes without leaving the GitHub Pages base path.
     */
    navigate(path) {
        const url = new URL(window.location.href);
        const baseHref = document.querySelector("base")?.getAttribute("href") || "/";
        const baseUrl = new URL(baseHref, url.origin);
        const relative = !path || path === "/" ? "./" : String(path).replace(/^\//, "");
        const nextUrl = new URL(relative, baseUrl);
        nextUrl.search = url.search;
        nextUrl.hash = "";
        const next = `${nextUrl.pathname}${nextUrl.search}`;
        const push = this._nativePushState || window.history.pushState.bind(window.history);
        push(null, "", next);
        window.dispatchEvent(new PopStateEvent("popstate"));
    },

    /**
     * Reads the used range of a named sheet as string cells (for settings storage).
     * Returns null when the sheet does not exist.
     */
    async readUsedRange(sheetName) {
        if (typeof Excel === "undefined") {
            throw new Error("Excel ist nicht verfügbar.");
        }

        return await Excel.run(async (context) => {
            const sheet = context.workbook.worksheets.getItemOrNullObject(sheetName);
            sheet.load("isNullObject");
            await context.sync();
            if (sheet.isNullObject) {
                return null;
            }

            const range = sheet.getUsedRangeOrNullObject();
            range.load(["values", "rowCount", "columnCount"]);
            await context.sync();
            if (range.isNullObject) {
                return { values: [], rowCount: 0, columnCount: 0 };
            }

            return {
                values: range.values.map(row => row.map(cell => cell == null ? null : String(cell))),
                rowCount: range.rowCount,
                columnCount: range.columnCount
            };
        });
    },

    /**
     * Creates or replaces a named sheet with a full 2D values grid (settings storage).
     * Sheets are very-hidden unless showSheet is true (Debug).
     */
    async writeSheet(sheetName, values, showSheet) {
        await Excel.run(async (context) => {
            let sheet = context.workbook.worksheets.getItemOrNullObject(sheetName);
            sheet.load("isNullObject");
            await context.sync();

            if (sheet.isNullObject) {
                sheet = context.workbook.worksheets.add(sheetName);
            }

            sheet.visibility = showSheet
                ? Excel.SheetVisibility.visible
                : Excel.SheetVisibility.veryHidden;

            const used = sheet.getUsedRangeOrNullObject();
            used.load("isNullObject");
            await context.sync();
            if (!used.isNullObject) {
                used.clear();
            }

            const rowCount = values.length;
            const columnCount = rowCount === 0 ? 1 : values[0].length;
            const target = sheet.getRangeByIndexes(0, 0, Math.max(rowCount, 1), Math.max(columnCount, 1));
            target.numberFormat = "@";
            if (rowCount > 0) {
                target.values = values;
                sheet.getRangeByIndexes(0, 0, 1, columnCount).format.font.bold = true;
            }

            await context.sync();
        });
    },


    /**
     * Sets visibility of an existing named sheet (visible vs veryHidden).
     */
    async setSheetVisibility(sheetName, showSheet) {
        await Excel.run(async (context) => {
            const sheet = context.workbook.worksheets.getItemOrNullObject(sheetName);
            sheet.load("isNullObject");
            await context.sync();
            if (sheet.isNullObject) {
                return;
            }

            sheet.visibility = showSheet
                ? Excel.SheetVisibility.visible
                : Excel.SheetVisibility.veryHidden;
            await context.sync();
        });
    },

    /**
     * Opens an Office dialog sized as a percentage of the screen (not the task pane).
     * dotNetRef receives OnDialogMessage(string) and OnDialogClosed().
     */
    openDialog(dotNetRef, url, heightPercent, widthPercent) {
        if (!this.isReady || typeof Office === "undefined" || !Office.context || !Office.context.ui) {
            return Promise.reject(new Error("Excel-Dialog ist nicht verfügbar."));
        }

        if (this._dialog) {
            this._dialog.close();
            this._dialog = null;
        }

        this._dialogDotNetRef = dotNetRef;

        return new Promise((resolve, reject) => {
            Office.context.ui.displayDialogAsync(
                url,
                { height: heightPercent, width: widthPercent },
                (result) => {
                    if (result.status === Office.AsyncResultStatus.Failed) {
                        const message = result.error && result.error.message
                            ? result.error.message
                            : "Dialog konnte nicht geöffnet werden.";
                        reject(new Error(message));
                        return;
                    }

                    this._dialog = result.value;
                    this._dialog.addEventHandler(Office.EventType.DialogMessageReceived, (arg) => {
                        dotNetRef.invokeMethodAsync("OnDialogMessage", arg.message || "");
                    });
                    this._dialog.addEventHandler(Office.EventType.DialogEventReceived, () => {
                        this._dialog = null;
                        this._notifyDialogClosed(dotNetRef);
                    });
                    resolve();
                });
        });
    },

    messageChild(message) {
        if (!this._dialog) {
            throw new Error("Kein Bearbeitungsfenster offen.");
        }

        this._dialog.messageChild(message);
    },

    /**
     * Closes the Office dialog. Always notifies Blazor OnDialogClosed — programmatic
     * dialog.close() often skips DialogEventReceived on desktop Excel.
     */
    closeDialog() {
        if (this._dialog) {
            this._dialog.close();
            this._dialog = null;
        }

        this._notifyDialogClosed(this._dialogDotNetRef);
    },

    _notifyDialogClosed(dotNetRef) {
        const ref = dotNetRef || this._dialogDotNetRef;
        this._dialogDotNetRef = null;
        if (!ref) {
            return;
        }

        try {
            ref.invokeMethodAsync("OnDialogClosed");
        } catch (e) {
            // Host may already be disposed.
        }
    },

    /**
     * Listens for task-pane messages inside the dialog. dotNetRef receives OnParentMessage(string).
     */
    registerParentChannel(dotNetRef) {
        if (typeof Office === "undefined" || !Office.context || !Office.context.ui) {
            return Promise.resolve();
        }

        return new Promise((resolve, reject) => {
            Office.context.ui.addHandlerAsync(
                Office.EventType.DialogParentMessageReceived,
                (arg) => {
                    dotNetRef.invokeMethodAsync("OnParentMessage", arg.message || "");
                },
                (result) => {
                    if (result.status === Office.AsyncResultStatus.Failed) {
                        reject(new Error("Nachrichten vom Aufgabenbereich sind nicht verfügbar."));
                        return;
                    }

                    resolve();
                });
        });
    },

    notifyParent(message) {
        if (typeof Office === "undefined" || !Office.context || !Office.context.ui ||
            typeof Office.context.ui.messageParent !== "function") {
            throw new Error("Das Fenster kann dem Aufgabenbereich keine Nachricht senden.");
        }

        Office.context.ui.messageParent(message);
    },

    /**
     * Captures Escape in the Office dialog (capture phase) so the host does not close
     * the window before Blazor can ask about unsaved changes.
     * dotNetRef receives OnDialogEscapeAsync().
     */
    registerDialogEscapeHandler(dotNetRef) {
        this.unregisterDialogEscapeHandler();
        this._dialogEscapeHandler = (event) => {
            if (!event || event.key !== "Escape") {
                return;
            }

            event.preventDefault();
            event.stopImmediatePropagation();
            dotNetRef.invokeMethodAsync("OnDialogEscapeAsync");
        };
        window.addEventListener("keydown", this._dialogEscapeHandler, true);
    },

    unregisterDialogEscapeHandler() {
        if (!this._dialogEscapeHandler) {
            return;
        }

        window.removeEventListener("keydown", this._dialogEscapeHandler, true);
        this._dialogEscapeHandler = null;
    },

    /**
     * Survives Office Escape/X when the host closes the dialog before keydown reaches the page.
     * Same-origin localStorage is shared with the task pane window.
     */
    writeDialogDraft(slot, json) {
        try {
            localStorage.setItem(this._dialogDraftKey(slot), json == null ? "" : String(json));
        } catch {
            // Quota or privacy mode — discard confirm after Escape will not be available.
        }
    },

    readDialogDraft(slot) {
        try {
            return localStorage.getItem(this._dialogDraftKey(slot));
        } catch {
            return null;
        }
    },

    clearDialogDraft(slot) {
        try {
            localStorage.removeItem(this._dialogDraftKey(slot));
        } catch {
            // ignore
        }
    },

    _dialogDraftKey(slot) {
        return "spmt4all.unsavedDialogDraft." + String(slot || "");
    },

    /**
     * Copies plain text to the system clipboard (Office dialog / task pane).
     */
    async copyTextToClipboard(text) {
        const value = text == null ? "" : String(text);
        if (navigator.clipboard && typeof navigator.clipboard.writeText === "function") {
            await navigator.clipboard.writeText(value);
            return;
        }

        const area = document.createElement("textarea");
        area.value = value;
        area.setAttribute("readonly", "");
        area.style.position = "fixed";
        area.style.left = "-9999px";
        document.body.appendChild(area);
        area.select();
        const ok = document.execCommand("copy");
        document.body.removeChild(area);
        if (!ok) {
            throw new Error("Zwischenablage nicht verfügbar.");
        }
    },

    _pickedDirectoryHandle: null,
    _pendingSavePick: null,
    pdfSaveHook: null,

    /**
     * Binds Abrechnungen als PDF so the folder picker opens inside the click, before Blazor continues.
     */
    bindPdfExportButton(button, dotNetRef) {
        if (!button || button.dataset.pdfBound === "1") {
            return;
        }

        button.dataset.pdfBound = "1";
        button.addEventListener("click", async () => {
            if (button.disabled || button.dataset.pdfBusy === "1") {
                return;
            }

            button.dataset.pdfBusy = "1";
            try {
                const pick = await this.pickSaveDirectory();
                await dotNetRef.invokeMethodAsync("OnPdfSavePickedAsync", (pick && pick.status) || "");
            } catch {
                await dotNetRef.invokeMethodAsync("OnPdfSavePickedAsync", "blocked");
            } finally {
                button.dataset.pdfBusy = "";
            }
        });
    },

    /**
     * Returns and clears the pick opened by the PDF button click.
     */
    takePendingSavePick() {
        const pending = this._pendingSavePick;
        this._pendingSavePick = null;
        return pending;
    },

    /**
     * Opens a folder picker while the click still has user activation.
     * Returns status picked, cancelled, blocked, or unsupported, plus folder name and directory when the host reports them.
     */
    async pickSaveDirectory() {
        if (this.pdfSaveHook && typeof this.pdfSaveHook.pickSaveDirectory === "function") {
            return this.pdfSaveHook.pickSaveDirectory();
        }

        this._pickedDirectoryHandle = null;
        this._pendingSavePick = null;
        if (typeof window.showDirectoryPicker !== "function") {
            const unsupported = { status: "unsupported", fileName: "", directory: "" };
            this._pendingSavePick = unsupported;
            return unsupported;
        }

        try {
            this._pickedDirectoryHandle = await window.showDirectoryPicker({
                id: "spmt4all-pdf",
                mode: "readwrite"
            });
            const location = this.describeSavedDirectory(this._pickedDirectoryHandle);
            const picked = { status: "picked", fileName: location.fileName, directory: location.directory };
            this._pendingSavePick = picked;
            return picked;
        } catch (error) {
            this._pickedDirectoryHandle = null;
            const name = error && error.name ? error.name : "";
            if (name === "AbortError") {
                const cancelled = { status: "cancelled", fileName: "", directory: "" };
                this._pendingSavePick = cancelled;
                return cancelled;
            }

            if (name === "SecurityError" || name === "NotAllowedError") {
                const blocked = { status: "blocked", fileName: "", directory: "" };
                this._pendingSavePick = blocked;
                return blocked;
            }

            throw error;
        }
    },

    /**
     * Reads the chosen folder name. A directory handle does not expose a full path by itself.
     */
    describeSavedDirectory(handle) {
        return { fileName: (handle && handle.name) || "", directory: "" };
    },

    /**
     * Normalizes the Blazor file payload to an array.
     * A class array that JS interop expands can arrive as one file object.
     */
    toSaveFileList(files) {
        if (!files) {
            return [];
        }

        if (Array.isArray(files)) {
            return files;
        }

        if (files.fileName || files.FileName) {
            return [files];
        }

        if (typeof files.length === "number") {
            return Array.prototype.slice.call(files);
        }

        return [];
    },

    /**
     * Writes each PDF into the folder chosen by pickSaveDirectory.
     */
    async writePickedDirectoryFiles(files) {
        if (this.pdfSaveHook && typeof this.pdfSaveHook.writePickedDirectoryFiles === "function") {
            return this.pdfSaveHook.writePickedDirectoryFiles(files);
        }

        const handle = this._pickedDirectoryHandle;
        if (!handle) {
            throw new Error("Kein Speicherordner gewählt.");
        }

        const list = this.toSaveFileList(files);
        if (list.length === 0) {
            throw new Error("Keine PDF-Dateien zum Speichern.");
        }

        try {
            for (const file of list) {
                const fileName = (file && (file.fileName || file.FileName)) || "";
                if (!fileName || fileName.includes("/") || fileName.includes("\\") || fileName.includes("..")) {
                    throw new Error("Ungültiger Dateiname.");
                }

                const source = this.toByteArray(file.content || file.Content);
                const fileHandle = await handle.getFileHandle(fileName, { create: true });
                const writable = await fileHandle.createWritable();
                await writable.write(source);
                await writable.close();
            }
        } catch (error) {
            const name = error && error.name ? error.name : "";
            if (name === "NotAllowedError" || name === "SecurityError") {
                throw new Error("In diesen Ordner kann nicht gespeichert werden.");
            }

            throw error;
        }
    },

    /**
     * Reads the chosen folder name and, after the PDFs were written, the directory when a written file exposes its path.
     */
    async resolvePickedDirectory() {
        if (this.pdfSaveHook && typeof this.pdfSaveHook.resolvePickedDirectory === "function") {
            return this.pdfSaveHook.resolvePickedDirectory();
        }

        const handle = this._pickedDirectoryHandle;
        const fileName = (handle && handle.name) || "";
        let directory = "";
        if (!handle || typeof handle.values !== "function") {
            return { fileName, directory };
        }

        try {
            for await (const entry of handle.values()) {
                if (!entry || entry.kind !== "file" || typeof entry.getFile !== "function") {
                    continue;
                }

                const file = await entry.getFile();
                const fullPath = file && (file.path || file.mozFullPath || "");
                if (typeof fullPath === "string" && fullPath.length > 0) {
                    const cut = Math.max(fullPath.lastIndexOf("\\"), fullPath.lastIndexOf("/"));
                    directory = cut > 0 ? fullPath.slice(0, cut) : "";
                    if (directory) {
                        break;
                    }
                }
            }
        } catch {
            directory = "";
        }

        return { fileName, directory };
    },

    /**
     * Drops a picked directory handle when writing finishes or content creation fails.
     */
    discardPickedDirectory() {
        this._pickedDirectoryHandle = null;
    },

    /**
     * Normalizes Blazor byte payloads to a Uint8Array.
     */
    toByteArray(bytes) {
        if (!bytes) {
            return new Uint8Array();
        }

        if (bytes instanceof Uint8Array) {
            return bytes;
        }

        if (Array.isArray(bytes)) {
            return Uint8Array.from(bytes);
        }

        if (typeof bytes === "string") {
            const binary = atob(bytes);
            const source = new Uint8Array(binary.length);
            for (let index = 0; index < binary.length; index++) {
                source[index] = binary.charCodeAt(index);
            }

            return source;
        }

        return Uint8Array.from(bytes);
    },

    /**
     * Excel E2E: optional Netto delta for Kontrollreport VAL-SC-07.
     */
    readE2EInjectControlDiff() {
        const value = window.__e2eInjectControlDiff;
        const number = typeof value === "number" ? value : Number(value);
        return Number.isFinite(number) ? number : null;
    },

    /**
     * Scrolls the active tab of a horizontally scrolling tab bar into view.
     */
    scrollActiveTabIntoView(tabBar) {
        if (!tabBar) {
            return;
        }

        const active = tabBar.querySelector(".tab.active");
        if (!active) {
            return;
        }

        const barRect = tabBar.getBoundingClientRect();
        const tabRect = active.getBoundingClientRect();
        if (tabRect.left < barRect.left || tabRect.right > barRect.right) {
            active.scrollIntoView({ inline: "nearest", block: "nearest" });
        }
    },

    /**
     * Hands the file to the regular browser download.
     */
    downloadFile(fileName, contentType, bytes) {
        const blob = new Blob([this.toByteArray(bytes)], { type: contentType || "application/octet-stream" });
        const url = URL.createObjectURL(blob);
        const link = document.createElement("a");
        link.href = url;
        link.download = fileName;
        document.body.appendChild(link);
        link.click();
        document.body.removeChild(link);
        URL.revokeObjectURL(url);
    }
};

window.excelInterop.start();

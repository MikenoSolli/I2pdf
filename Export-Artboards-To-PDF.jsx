/**********************************************************************************
 * Export-Artboards-To-PDF.jsx
 *
 * Adobe Illustrator ExtendScript – Professional Print Production
 * --------------------------------------------------------------
 * Exports EVERY artboard in the active document as its OWN, individual PDF file
 * using the native "Save As -> Adobe PDF" engine and the built-in
 * "[High Quality Print]" preset.
 *
 * This is the exact same code path as:
 *      File -> Save As -> Adobe PDF -> (Use Artboards / Range) -> High Quality Print
 *
 * It is NOT "Export for Screens" and NOT a raster (PNG/JPG) workflow, so vector
 * artwork, live text, CMYK color, embedded images, compression and transparency
 * all behave identically to a manual "Save As PDF".
 *
 * Tested conceptually against Illustrator CC 2020 – 2026.
 *
 * ------------------------------------------------------------------------------
 * WHY THIS APPROACH (ExtendScript limitations analysis)
 * ------------------------------------------------------------------------------
 * 1. The only scripting API that reproduces "Save As -> Adobe PDF" is
 *        document.saveAs(fileObject, new PDFSaveOptions())
 *    Anything else (exportFile / ExportType.PNG24, "Export for Screens",
 *    the ExportForScreens API, etc.) is a different engine and does NOT honor a
 *    named PDF preset the same way. We deliberately use saveAs + PDFSaveOptions.
 *
 * 2. PDFSaveOptions.pDFPreset accepts the name of any installed Adobe PDF preset.
 *    Passing "[High Quality Print]" makes Illustrator load that preset's
 *    compression, color, transparency and marks settings verbatim – so quality
 *    matches a manual save exactly. We only override a handful of properties
 *    (artboard range, editability) and let the preset drive everything else.
 *    Touching low-level color/compression enums is avoided on purpose because
 *    those enum names have shifted between versions and are the usual cause of
 *    "unsupported API" failures.
 *
 * 3. To get ONE PDF PER ARTBOARD we set:
 *        options.saveMultipleArtboards = true;   // write separate files
 *        options.artboardRange        = "N";     // ...but only for artboard N
 *    Looping N over every artboard yields multiple PDF files (not a single
 *    multi-page PDF, and not one giant file).
 *
 * 4. Naming caveat: when saveMultipleArtboards is true, Illustrator decides the
 *    final on-disk file name itself (it appends the artboard name/number to the
 *    base name, and the exact separator has changed across versions). Because we
 *    cannot force an exact name through saveAs, we snapshot the folder before the
 *    save, detect the file Illustrator actually created, then RENAME it to the
 *    clean, sanitized name we want. This makes the output names deterministic on
 *    every Illustrator version.
 *
 * Author: (generated) – free to modify for your studio's pipeline.
 **********************************************************************************/

#target illustrator

(function () {

    // ---- 0. Basic guards -----------------------------------------------------
    if (app.documents.length === 0) {
        alert("Please open a document before running this script.");
        return;
    }

    var doc = app.activeDocument;

    if (doc.artboards.length === 0) {
        alert("The active document has no artboards.");
        return;
    }

    // ---- 1. Resolve the PDF preset ------------------------------------------
    // Built-in presets are exposed with square brackets, e.g. "[High Quality Print]".
    // Older installs / localized versions may list it without brackets, so we
    // probe app.PDFPresetsList and fall back gracefully.
    var PDF_PRESET = resolvePreset([
        "[High Quality Print]",
        "High Quality Print"
    ]);

    if (PDF_PRESET === null) {
        // Not fatal – Illustrator will still apply sensible defaults – but warn.
        if (!confirm("The 'High Quality Print' PDF preset was not found in this\n" +
                     "Illustrator install. Continue with Illustrator defaults?")) {
            return;
        }
        PDF_PRESET = "[High Quality Print]"; // best effort
    }

    // ---- 2. Ask the user for an output folder -------------------------------
    var outFolder = Folder.selectDialog("Choose a folder for the exported PDF files");
    if (outFolder === null) {
        return; // user cancelled – exit silently
    }

    // ---- 3. Remember state we must restore later ----------------------------
    var originalArtboardIndex = doc.artboards.getActiveArtboardIndex();

    // Track final names so two artboards can never overwrite each other.
    var usedNames = {};

    var exported = 0;
    var failures = [];

    // ---- 4. Loop through every artboard -------------------------------------
    for (var i = 0; i < doc.artboards.length; i++) {

        try {
            var ab = doc.artboards[i];

            // --- 4a. Work out a clean, unique file name --------------------
            var rawName = (ab.name === null) ? "" : trim(ab.name);
            if (rawName === "") {
                // Unnamed artboard -> Artboard_01, Artboard_02, ...
                rawName = "Artboard_" + pad(i + 1, 2);
            }

            var baseName = uniqueName(sanitize(rawName), usedNames);
            var targetName = baseName + ".pdf";
            var targetFile = new File(outFolder.fsName + "/" + targetName);

            // Make the active artboard match the one we are exporting. Not
            // strictly required for the range export, but keeps the document
            // state predictable if any effect depends on the active artboard.
            doc.artboards.setActiveArtboardIndex(i);

            // --- 4b. Build the PDF save options (per iteration) ------------
            var opts = buildPdfOptions(PDF_PRESET, i + 1);

            // --- 4c. Snapshot the folder so we can find what gets written --
            var before = snapshotPdfNames(outFolder);

            // --- 4d. Perform the actual "Save As -> Adobe PDF" ------------
            // We hand Illustrator the desired base name; it may append the
            // artboard name/number. We reconcile that immediately below.
            doc.saveAs(targetFile, opts);

            // --- 4e. Find the file Illustrator really created -------------
            var created = firstNewPdf(outFolder, before);

            if (created === null) {
                // Extremely defensive: maybe it wrote exactly what we asked for
                // and the snapshot already contained a same-named leftover.
                if (targetFile.exists) {
                    created = targetFile;
                } else {
                    throw new Error("No PDF file was produced for this artboard.");
                }
            }

            // --- 4f. Rename to our clean, deterministic name --------------
            if (decodeURI(created.name) !== targetName) {
                // Remove a stale target (e.g. from a previous run) first,
                // otherwise File.rename() will fail.
                if (targetFile.exists && targetFile.fsName !== created.fsName) {
                    targetFile.remove();
                }
                created.rename(targetName);
            }

            exported++;

        } catch (eArtboard) {
            failures.push("Artboard " + (i + 1) + ": " + eArtboard.message);
        }
    }

    // ---- 5. Restore original state ------------------------------------------
    try {
        doc.artboards.setActiveArtboardIndex(originalArtboardIndex);
    } catch (eRestore) {
        // Non-fatal – ignore.
    }

    // ---- 6. Completion report -----------------------------------------------
    var msg = "Done.\n\n" +
              exported + " of " + doc.artboards.length +
              " artboard(s) exported as PDF to:\n" + outFolder.fsName;

    if (failures.length > 0) {
        msg += "\n\nThe following artboards could not be exported:\n - " +
               failures.join("\n - ");
    }

    alert(msg);


    /* =============================================================
     *  HELPER FUNCTIONS
     * ============================================================= */

    /**
     * Build a PDFSaveOptions object that mirrors a manual
     * "Save As -> Adobe PDF -> High Quality Print", exporting ONE artboard.
     *
     * @param {String} presetName  Name of the Adobe PDF preset to load.
     * @param {Number} oneBasedIdx 1-based index of the artboard to export.
     * @return {PDFSaveOptions}
     */
    function buildPdfOptions(presetName, oneBasedIdx) {
        var o = new PDFSaveOptions();

        // Load ALL settings from the named preset. This is what guarantees the
        // output matches a manual High Quality Print save: compression, image
        // downsampling, color handling (CMYK preserved), transparency, marks.
        o.pDFPreset = presetName;

        // Write a SEPARATE file, but only for this single artboard -> one PDF
        // per artboard when looped. This is the core of "multiple PDFs".
        o.saveMultipleArtboards = true;
        o.artboardRange = String(oneBasedIdx);

        // Reduce file size: disable "Preserve Illustrator Editing Capabilities".
        // (The HQP preset already sets this false; we make it explicit.)
        o.preserveEditability = false;

        // Never auto-open the PDF in Acrobat during a batch.
        o.viewAfterSaving = false;

        // NOTE on the remaining requirements – all satisfied by the preset:
        //   * Vector artwork & live text  -> preserved (no rasterization here).
        //   * CMYK colors                 -> HQP uses "No Color Conversion".
        //   * Embedded images             -> preserved (downsampled per preset).
        //   * Print-quality compression   -> driven by the preset.
        //   * Bleed                       -> taken from the document/preset;
        //                                    we intentionally do NOT override the
        //                                    bleed enums (they vary by version).
        //   * Transparency                -> HQP keeps live transparency; it does
        //                                    NOT force flattening.
        // We deliberately avoid setting low-level color/compression/flattening
        // enums to stay compatible across CC 2020-2026.

        return o;
    }

    /**
     * Return the first installed preset name from a list of candidates,
     * or null if none are present.
     */
    function resolvePreset(candidates) {
        var list;
        try {
            list = app.PDFPresetsList; // array of strings
        } catch (e) {
            return candidates[0]; // API not available -> best effort
        }
        for (var c = 0; c < candidates.length; c++) {
            for (var p = 0; p < list.length; p++) {
                if (list[p] === candidates[c]) {
                    return candidates[c];
                }
            }
        }
        return null;
    }

    /**
     * Strip characters that are illegal in Windows/macOS file names and tidy up.
     * Illegal set:  \ / : * ? " < > |  plus control chars.
     */
    function sanitize(name) {
        // Replace illegal characters with a space, then collapse.
        var cleaned = name.replace(/[\\\/:\*\?"<>\|\r\n\t]/g, " ");
        // Remove other control characters (0x00-0x1F).
        cleaned = cleaned.replace(/[\x00-\x1F]/g, "");
        // Collapse runs of whitespace.
        cleaned = cleaned.replace(/\s+/g, " ");
        cleaned = trim(cleaned);
        // Windows disallows trailing dots/spaces.
        cleaned = cleaned.replace(/[\. ]+$/g, "");
        // Never allow an empty result.
        if (cleaned === "") {
            cleaned = "Artboard";
        }
        return cleaned;
    }

    /**
     * Ensure a name is unique within this run (case-insensitive) by appending
     * _2, _3, ... when needed. Records the chosen name in the map.
     */
    function uniqueName(base, map) {
        var candidate = base;
        var key = candidate.toLowerCase();
        var n = 2;
        while (map[key] === true) {
            candidate = base + "_" + n;
            key = candidate.toLowerCase();
            n++;
        }
        map[key] = true;
        return candidate;
    }

    /** Zero-pad a number to the requested width, e.g. pad(3,2) -> "03". */
    function pad(num, width) {
        var s = String(num);
        while (s.length < width) {
            s = "0" + s;
        }
        return s;
    }

    /** ExtendScript has no String.trim() in older engines. */
    function trim(s) {
        return String(s).replace(/^\s+/, "").replace(/\s+$/, "");
    }

    /** Snapshot the (decoded) names of every *.pdf currently in the folder. */
    function snapshotPdfNames(folder) {
        var map = {};
        var files = folder.getFiles("*.pdf");
        for (var f = 0; f < files.length; f++) {
            map[decodeURI(files[f].name)] = true;
        }
        return map;
    }

    /**
     * Return the first *.pdf in the folder whose name is NOT in the given
     * "before" snapshot – i.e. the file the last save just created.
     */
    function firstNewPdf(folder, beforeMap) {
        var files = folder.getFiles("*.pdf");
        for (var f = 0; f < files.length; f++) {
            if (beforeMap[decodeURI(files[f].name)] !== true) {
                return files[f];
            }
        }
        return null;
    }

})();

/* Illustrator 2022 ExtendScript. The PowerShell entry point supplies the plan as data. */
function runBatchLayout(plan) {
    var EPS = 0.02;
    var copy = null;
    var source = null;
    var oldInteraction = app.userInteractionLevel;
    var oldCoordinates = app.coordinateSystem;

    function fail(message) { throw new Error(message); }
    function rectOf(bounds) { return [bounds[0], bounds[1], bounds[2], bounds[3]]; }
    function overlaps(a, b) {
        return Math.min(a[2], b[2]) - Math.max(a[0], b[0]) > EPS &&
            Math.min(a[1], b[1]) - Math.max(a[3], b[3]) > EPS;
    }
    function inside(a, b) {
        return a[0] >= b[0] - EPS && a[1] <= b[1] + EPS &&
            a[2] <= b[2] + EPS && a[3] >= b[3] - EPS;
    }
    function near(a, b) {
        if (a.length !== b.length) { return false; }
        for (var i = 0; i < a.length; i++) {
            if (Math.abs(a[i] - b[i]) > EPS) { return false; }
        }
        return true;
    }
    function union(a, b) {
        return [Math.min(a[0], b[0]), Math.max(a[1], b[1]), Math.max(a[2], b[2]), Math.min(a[3], b[3])];
    }
    function shifted(a, dx, dy) { return [a[0] + dx, a[1] + dy, a[2] + dx, a[3] + dy]; }
    function label(item) { return String(item.name || item.typename); }

    function intersectsTemplate(bounds, board) {
        // Also detect degenerate paths such as straight lines.
        return inside(bounds, board) || (
            bounds[0] <= board[2] && bounds[2] >= board[0] &&
            bounds[3] <= board[1] && bounds[1] >= board[3]
        );
    }
    function colorFingerprint(color) {
        if (!color) { return ''; }
        switch (color.typename) {
        case 'NoColor': return 'none';
        case 'RGBColor': return ['RGB', color.red, color.green, color.blue].join(':');
        case 'CMYKColor': return ['CMYK', color.cyan, color.magenta, color.yellow, color.black].join(':');
        case 'GrayColor': return ['gray', color.gray].join(':');
        case 'LabColor': return ['Lab', color.l, color.a, color.b].join(':');
        case 'SpotColor': return ['spot', color.spot.name, color.tint].join(':');
        default: fail('Unsupported text color type: ' + color.typename);
        }
    }
    function characterStyle(range) {
        var a = range.characterAttributes;
        return [a.textFont ? a.textFont.name : '', a.size, a.leading, a.tracking,
            a.autoLeading, a.horizontalScale, a.verticalScale, a.baselineShift, a.rotation,
            a.strokeWeight, String(a.kerningMethod), String(a.capitalization),
            colorFingerprint(a.fillColor), colorFingerprint(a.strokeColor),
            typeof range.getLocalCharOverridesJSON === 'function' ? range.getLocalCharOverridesJSON() : ''].join('\u001f');
    }
    function paragraphStyle(frame) {
        var range = frame.paragraphs[0];
        var p = range.paragraphAttributes;
        return [String(p.justification), p.autoLeadingAmount, p.firstLineIndent, p.leftIndent,
            p.rightIndent, p.spaceBefore, p.spaceAfter, p.hyphenation,
            typeof range.getLocalParaOverridesJSON === 'function' ? range.getLocalParaOverridesJSON() : ''].join('\u001f');
    }
    function uniformStyle(frame) {
        var all = frame.characters;
        if (!all.length || frame.paragraphs.length !== 1 || /[\r\n\u0003\u2028\u2029]/.test(frame.contents)) {
            fail('Target must contain a nonempty single paragraph: ' + label(frame));
        }
        var first = characterStyle(all[0]);
        if (!all[0].characterAttributes.textFont) { fail('Cannot verify target font: ' + label(frame)); }
        for (var i = 1; i < all.length; i++) {
            if (characterStyle(all[i]) !== first) { fail('Mixed text styles: ' + label(frame)); }
        }
        return first + '\u001e' + paragraphStyle(frame);
    }
    function matchField(frame, columns) {
        var byName = -1;
        var byToken = -1;
        var token = /^\{\{([^{}]+)\}\}$/.exec(frame.contents);
        var name = String(frame.name);
        for (var i = 0; i < columns.length; i++) {
            if (columns[i].target === name) { byName = i; }
            if (token && columns[i].target === token[1]) { byToken = i; }
        }
        if ((token && byToken < 0) || (byName >= 0 && byToken >= 0 && byName !== byToken) ||
                (!token && /\{\{[^{}]+\}\}/.test(frame.contents))) {
            fail('Unmapped, conflicting or partial placeholder in text: ' + label(frame));
        }
        return byName >= 0 ? byName : byToken;
    }
    function scanItem(item, path, fields, columns) {
        if (item.locked || item.hidden) { fail('Hidden or locked template artwork: ' + label(item)); }
        if (item.visibilityVariable) { fail('Variable-bound artwork: ' + label(item)); }
        if (item.typename === 'GroupItem') {
            var children = item.pageItems;
            for (var i = 0; i < children.length; i++) {
                if (children[i].parent === item) { scanItem(children[i], path.concat(i), fields, columns); }
            }
            return;
        }
        if (item.typename === 'PlacedItem' || item.typename === 'PluginItem' || item.typename === 'NonNativeItem') {
            fail('Unsupported template artwork: ' + label(item));
        }
        if (item.typename !== 'TextFrame') { return; }
        if ((item.kind === TextType.AREATEXT && (item.nextFrame || item.previousFrame)) ||
                item.contentVariable) {
            fail('Threaded or variable-bound template text: ' + label(item));
        }
        var index = matchField(item, columns);
        if (index < 0) { return; }
        if (fields[index]) { fail('Multiple text frames match field: ' + columns[index].target); }
        if (item.kind !== TextType.POINTTEXT || item.orientation !== TextOrientation.HORIZONTAL) {
            fail('Mapped field must use horizontal point text: ' + label(item));
        }
        fields[index] = { path: path, style: uniformStyle(item), anchor: [item.anchor[0], item.anchor[1]],
            original: item.contents };
    }
    function findByPath(roots, path) {
        var item = roots[path[0]];
        for (var i = 1; i < path.length; i++) { item = item.pageItems[path[i]]; }
        return item;
    }
    function scanLayers(layers, inheritedBlocked, template, state, columns) {
        for (var layerIndex = 0; layerIndex < layers.length; layerIndex++) {
            var layer = layers[layerIndex];
            var blocked = inheritedBlocked || layer.locked || !layer.visible;
            var items = layer.pageItems;
            for (var i = 0; i < items.length; i++) {
                var item = items[i];
                if (item.parent !== layer) { continue; }
                var bounds = rectOf(item.visibleBounds);
                state.extent = union(state.extent, bounds);
                if (!intersectsTemplate(bounds, template)) { continue; }
                if (blocked) { fail('Hidden or locked template layer: ' + layer.name); }
                if (!inside(bounds, template)) { fail('Artwork crosses the template artboard edge: ' + label(item)); }
                for (var j = 0; j < state.boards.length; j++) {
                    if (j !== state.index && intersectsTemplate(bounds, state.boards[j])) {
                        fail('Template artwork is shared with another artboard: ' + label(item));
                    }
                }
                scanItem(item, [state.roots.length], state.fields, columns);
                state.roots.push(item);
            }
            scanLayers(layer.layers, blocked, template, state, columns);
        }
    }
    function buildGrid(state, template, plan, below) {
        var width = template[2] - template[0];
        var height = template[1] - template[3];
        // 0.1 pt separates edges even where the requested gap is zero.
        var startX = below ? state.extent[0] : state.extent[2] + Math.max(0.1, plan.gapX);
        var startY = below ? state.extent[3] - Math.max(0.1, plan.gapY) : state.extent[1];
        var rects = [];
        for (var i = 0; i < plan.rows.length; i++) {
            var slot = plan.rows[i].gridSlot === undefined ? i : plan.rows[i].gridSlot;
            var x = startX + (slot % plan.columnsPerRow) * (width + plan.gapX);
            var y = startY - Math.floor(slot / plan.columnsPerRow) * (height + plan.gapY);
            rects.push([x, y, x + width, y - height]);
        }
        return rects;
    }
    function pickGrid(state, template, plan) {
        // Prefer the grid with the smaller long edge. Illustrator enforces canvas limits.
        var right = buildGrid(state, template, plan, false);
        var below = buildGrid(state, template, plan, true);
        function extent(grid) {
            var bounds = state.extent;
            for (var i = 0; i < grid.length; i++) { bounds = union(bounds, grid[i]); }
            return Math.max(bounds[2] - bounds[0], bounds[1] - bounds[3]);
        }
        return extent(right) <= extent(below) ? right : below;
    }
    function uniqueName(index, names) {
        var base = 'Record ' + ('000' + (index + 1)).slice(-3);
        var candidate = base;
        var suffix = 2;
        while (names['#' + candidate.toLowerCase()]) { candidate = base + ' (' + suffix++ + ')'; }
        names['#' + candidate.toLowerCase()] = true;
        return candidate;
    }

    try {
        if (!app.documents.length) { fail('Open the saved template in Illustrator first.'); }
        source = app.activeDocument;
        var expected = new File(plan.source);
        var staged = new File(plan.stage);
        if (!source.saved || source.fullName.fsName.toLowerCase() !== expected.fsName.toLowerCase()) {
            fail('The active Illustrator document changed or has unsaved edits.');
        }
        var boardIndex = plan.artboardIndex === null ? source.artboards.getActiveArtboardIndex() : plan.artboardIndex;
        if (!staged.exists || staged.fsName.toLowerCase() === expected.fsName.toLowerCase()) {
            fail('A separate working copy is required.');
        }
        for (var d = 0; d < app.documents.length; d++) {
            if (app.documents[d].saved && app.documents[d].fullName.fsName.toLowerCase() === staged.fsName.toLowerCase()) {
                fail('The working copy is already open.');
            }
        }
        app.userInteractionLevel = UserInteractionLevel.DONTDISPLAYALERTS;
        app.coordinateSystem = CoordinateSystem.DOCUMENTCOORDINATESYSTEM;
        copy = app.open(staged);
        if (copy.fullName.fsName.toLowerCase() !== staged.fsName.toLowerCase()) {
            fail('Illustrator opened a different document.');
        }
        if (copy.placedItems.length) { fail('Embed linked artwork in a separate template copy before batching.'); }
        if (Number(copy.scaleFactor) > 1) { fail('Large Canvas documents are outside this batch mode.'); }

        var existing = copy.artboards.length;
        if (boardIndex < 0 || boardIndex >= existing) { fail('Template artboard index is out of range.'); }
        if (existing + plan.rows.length > 1000) { fail('The batch would exceed 1,000 total artboards.'); }
        var template = rectOf(copy.artboards[boardIndex].artboardRect);
        var state = { index: boardIndex, extent: template, boards: [], roots: [], fields: [] };
        var names = {};
        var i, j;
        for (i = 0; i < existing; i++) {
            var originalBoard = copy.artboards[i];
            state.boards.push(rectOf(originalBoard.artboardRect));
            state.extent = union(state.extent, state.boards[i]);
            names['#' + originalBoard.name.toLowerCase()] = true;
            if (i !== boardIndex && overlaps(template, state.boards[i])) {
                fail('The template artboard overlaps another existing artboard.');
            }
        }
        scanLayers(copy.layers, false, template, state, plan.columns);
        for (i = 0; i < plan.columns.length; i++) {
            if (!state.fields[i]) { fail('No unique template text frame for field: ' + plan.columns[i].target); }
        }

        var grid = pickGrid(state, template, plan);
        var results = [];
        var clones = [];
        for (i = 0; i < grid.length; i++) {
            var destination = grid[i];
            var dx = destination[0] - template[0];
            var dy = destination[1] - template[1];
            var artboard = copy.artboards.add(destination);
            artboard.name = uniqueName(i, names);
            if (!near(rectOf(artboard.artboardRect), destination)) { fail('Illustrator shifted a generated artboard.'); }
            var roots = [];
            for (j = 0; j < state.roots.length; j++) {
                var original = state.roots[j];
                var duplicate = original.duplicate(original, ElementPlacement.PLACEAFTER);
                duplicate.translate(dx, dy, true, true, true, true);
                roots.push(duplicate);
            }
            var row = plan.rows[i];
            for (j = 0; j < state.fields.length; j++) {
                var field = state.fields[j];
                var target = findByPath(roots, field.path);
                if (target.typename !== 'TextFrame' || target.contents !== field.original) {
                    fail('The duplicated text frame could not be identified.');
                }
                try {
                    target.contents = row.values[j];
                    var missingTable = j === plan.missingTableValueIndex && row.values[j] === '';
                    if (target.contents !== row.values[j] || (!missingTable && uniformStyle(target) !== field.style) ||
                            !near(target.anchor, [field.anchor[0] + dx, field.anchor[1] + dy])) {
                        fail('Text, styling or anchor verification failed.');
                    }
                } catch (error) {
                    fail('Row ' + row.row + ', field ' + plan.columns[j].target + ': ' + error.message);
                }
            }
            clones.push(roots);
            results.push({ sourceRow: row.row, artboardIndex: existing + i, artboardName: artboard.name,
                boundsPt: destination, warnings: [] });
        }

        for (i = 0; i < state.fields.length; i++) {
            var item = findByPath(state.roots, state.fields[i].path);
            if (item.contents !== state.fields[i].original || uniformStyle(item) !== state.fields[i].style ||
                    !near(item.anchor, state.fields[i].anchor)) {
                fail('Original template text verification failed.');
            }
        }
        if (copy.artboards.length !== existing + plan.rows.length) { fail('Artboard count mismatch.'); }
        for (i = 0; i < existing; i++) {
            if (!near(rectOf(copy.artboards[i].artboardRect), state.boards[i])) { fail('An original artboard moved.'); }
        }
        var allBoards = state.boards.concat(grid);
        for (i = 0; i < grid.length; i++) {
            var result = results[i];
            for (j = 0; j < result.artboardIndex; j++) {
                if (overlaps(grid[i], allBoards[j])) { fail('Generated artboards overlap.'); }
            }
            for (j = 0; j < clones[i].length; j++) {
                var bounds = rectOf(clones[i][j].visibleBounds);
                if (inside(bounds, grid[i])) { continue; }
                for (var k = 0; k < allBoards.length; k++) {
                    if (k !== result.artboardIndex && overlaps(bounds, allBoards[k])) {
                        fail('Row ' + result.sourceRow + ': artwork enters another artboard. Increase spacing or review the template.');
                    }
                }
                result.warnings.push('Artwork outside its artboard: ' + label(clones[i][j]));
            }
        }

        copy.artboards.setActiveArtboardIndex(boardIndex);
        copy.save();
        if (!copy.saved) { fail('Illustrator did not save the verified copy.'); }
        return { ok: true, applicationVersion: app.version, templateIndex: boardIndex,
            templateName: copy.artboards[boardIndex].name, originalArtboards: existing,
            finalArtboards: copy.artboards.length, templateRootItems: state.roots.length,
            records: results };
    } catch (error) {
        return { ok: false, error: String(error.message || error), line: error.line || null };
    } finally {
        try {
            if (copy) { copy.close(SaveOptions.DONOTSAVECHANGES); }
            if (source) { source.activate(); }
        } finally {
            app.coordinateSystem = oldCoordinates;
            app.userInteractionLevel = oldInteraction;
        }
    }
}

// ExtendScript builds where JSON is absent still return a structured result.
function layoutJson(value) {
    if (value === null) { return 'null'; }
    if (typeof value === 'number' || typeof value === 'boolean') { return String(value); }
    if (typeof value === 'string') {
        return '"' + value.replace(/[\x00-\x1f"\\]/g, function (character) {
            return '\\u' + ('0000' + character.charCodeAt(0).toString(16)).slice(-4);
        }) + '"';
    }
    var output = [];
    var key;
    if (value instanceof Array) {
        for (key = 0; key < value.length; key++) { output.push(layoutJson(value[key])); }
        return '[' + output.join(',') + ']';
    }
    for (key in value) {
        if (Object.prototype.hasOwnProperty.call(value, key)) {
            output.push(layoutJson(key) + ':' + layoutJson(value[key]));
        }
    }
    return '{' + output.join(',') + '}';
}

/* converter.js — pure logic for TextGrid → Excel _Instance rows.
 * Works in browser (attaches to window.TGC) and Node (module.exports).
 * NO DOM, NO file I/O here — just parsing + mapping.
 */
(function (root, factory) {
  if (typeof module === 'object' && module.exports) {
    module.exports = factory();
  } else {
    root.TGC = factory();
  }
})(typeof self !== 'undefined' ? self : this, function () {
  'use strict';

  // "00:02.793" or "2.793" -> seconds (float). null if unparseable.
  function timeToSeconds(v) {
    if (v === null || v === undefined) return null;
    var s = String(v).trim();
    if (s === '') return null;
    if (s.indexOf(':') === -1) {
      var f = parseFloat(s);
      return isNaN(f) ? null : f;
    }
    var parts = s.split(':');
    var mm = parseInt(parts[0], 10);
    var ss = parseFloat(parts[1]);
    if (isNaN(mm) || isNaN(ss)) return null;
    return mm * 60 + ss;
  }

  // seconds -> "mm:ss.xxx"
  function secondsToTime(sec) {
    if (sec === null || sec === undefined || isNaN(sec)) return '';
    var m = Math.floor(sec / 60);
    var s = sec - m * 60;
    var ss = s.toFixed(3);
    if (s < 10) ss = '0' + ss;
    return (m < 10 ? '0' + m : '' + m) + ':' + ss;
  }

  // Parse a long-format (.TextGrid "ooTextFile") string.
  // Returns { xmin, xmax, tiers: [ {tierClass, name, points:[{time,mark}], intervals:[{xmin,xmax,text}]} ] }
  function parseTextGrid(text) {
    var lines = text.split(/\r\n|\r|\n/);
    function rhs(line) {
      var idx = line.indexOf('=');
      if (idx === -1) return '';
      var v = line.slice(idx + 1).trim();
      // strip surrounding quotes if present
      if (v.length >= 2 && v.charAt(0) === '"' && v.charAt(v.length - 1) === '"') {
        v = v.slice(1, -1);
      }
      return v;
    }
    var tiers = [];
    var curTier = null;
    var seenFirstTier = false;
    var gXmin = null, gXmax = null;
    var i, j;
    for (i = 0; i < lines.length; i++) {
      var ln = lines[i].trim();
      if (!seenFirstTier && ln.indexOf('xmin =') === 0) {
        gXmin = parseFloat(rhs(ln));
      } else if (!seenFirstTier && ln.indexOf('xmax =') === 0) {
        gXmax = parseFloat(rhs(ln));
      } else if (ln.indexOf('class =') === 0) {
        seenFirstTier = true;
        curTier = { tierClass: rhs(ln), name: '', points: [], intervals: [] };
        tiers.push(curTier);
      } else if (curTier && ln.indexOf('name =') === 0 && curTier.name === '') {
        curTier.name = rhs(ln);
      } else if (curTier && /^points\s*\[\d+\]:/.test(ln)) {
        var time = null, mark = '';
        for (j = i + 1; j < Math.min(i + 4, lines.length); j++) {
          var sub = lines[j].trim();
          if (sub.indexOf('number =') === 0) time = parseFloat(rhs(sub));
          else if (sub.indexOf('mark =') === 0) mark = rhs(sub);
        }
        if (time !== null && !isNaN(time)) curTier.points.push({ time: time, mark: mark });
      } else if (curTier && /^intervals\s*\[\d+\]:/.test(ln)) {
        var ixmin = null, ixmax = null, itext = '';
        for (j = i + 1; j < Math.min(i + 5, lines.length); j++) {
          var sub2 = lines[j].trim();
          if (sub2.indexOf('xmin =') === 0) ixmin = parseFloat(rhs(sub2));
          else if (sub2.indexOf('xmax =') === 0) ixmax = parseFloat(rhs(sub2));
          else if (sub2.indexOf('text =') === 0) itext = rhs(sub2);
        }
        if (ixmin !== null) curTier.intervals.push({ xmin: ixmin, xmax: ixmax, text: itext });
      }
    }
    return { xmin: gXmin, xmax: gXmax, tiers: tiers };
  }

  // Split a PointTier mark "category: free note" -> {category, note}
  // If no colon: whole thing is category, note = "".
  function parseMark(mark) {
    if (!mark) return { category: '', note: '' };
    var idx = mark.indexOf(':');
    if (idx === -1) return { category: mark.trim(), note: '' };
    return {
      category: mark.slice(0, idx).trim(),
      note: mark.slice(idx + 1).trim()
    };
  }

  // segments: array of { segmentId, startSec, endSec, speaker, usable }
  // returns matching segmentId (string) or null.
  function findSegmentId(timeSec, segments) {
    for (var k = 0; k < segments.length; k++) {
      var seg = segments[k];
      if (seg.startSec !== null && seg.endSec !== null &&
          timeSec >= seg.startSec && timeSec <= seg.endSec) {
        return seg.segmentId;
      }
    }
    return null;
  }

  // Normalize raw Segments-sheet rows (array of arrays, first row = header)
  // into [{ childId, fileId, segmentId, startSec, endSec, speaker, usable }]
  function normalizeSegments(rows) {
    if (!rows || rows.length < 2) return { segments: [], childId: '', fileId: '' };
    var header = rows[0].map(function (h) { return String(h || '').trim(); });
    var idx = {};
    header.forEach(function (h, ci) { idx[h] = ci; });
    var need = ['Segment_ID', 'Start_Time', 'End_Time'];
    for (var n = 0; n < need.length; n++) {
      if (!(need[n] in idx)) {
        throw new Error('Segments sheet missing column: ' + need[n] +
          ' (found: ' + header.join(', ') + ')');
      }
    }
    var segs = [];
    var childId = '', fileId = '';
    for (var r = 1; r < rows.length; r++) {
      var row = rows[r];
      if (!row || row.length === 0) continue;
      var segId = row[idx['Segment_ID']];
      if (segId === null || segId === undefined || String(segId).trim() === '') continue;
      var startSec = timeToSeconds(row[idx['Start_Time']]);
      var endSec = timeToSeconds(row[idx['End_Time']]);
      if (childId === '' && 'Child_ID' in idx) childId = String(row[idx['Child_ID']] || '').trim();
      if (fileId === '' && 'File_ID' in idx) fileId = String(row[idx['File_ID']] || '').trim();
      segs.push({
        segmentId: String(segId).trim(),
        startSec: startSec,
        endSec: endSec,
        speaker: 'Speaker' in idx ? String(row[idx['Speaker']] || '').trim() : '',
        usable: 'Usable' in idx ? String(row[idx['Usable']] || '').trim() : ''
      });
    }
    return { segments: segs, childId: childId, fileId: fileId };
  }

  // Main conversion.
  // textgridText: string contents of .TextGrid
  // segmentRows: array-of-arrays from the Excel "Segments" sheet (incl header)
  // opts: { annotatorId }
  // Returns { domain, tierName, rows, warnings, columns }
  function convert(textgridText, segmentRows, opts) {
    opts = opts || {};
    var tg = parseTextGrid(textgridText);
    var segInfo = normalizeSegments(segmentRows);
    var segments = segInfo.segments;

    // find an instances_A / instances_B / instances_C PointTier (TextTier)
    var instTier = null;
    for (var t = 0; t < tg.tiers.length; t++) {
      var tier = tg.tiers[t];
      if (/^instances_[ABC]$/i.test(tier.name) &&
          (tier.tierClass === 'TextTier' || tier.points.length > 0)) {
        instTier = tier;
        break;
      }
    }
    if (!instTier) {
      throw new Error('No PointTier named instances_A / instances_B / instances_C found in the TextGrid. ' +
        'Tiers present: ' + tg.tiers.map(function (x) { return x.name + ' (' + x.tierClass + ')'; }).join('; '));
    }
    var domain = instTier.name.slice(-1).toUpperCase();

    var columns = (domain === 'A')
      ? ['Child_ID', 'File_ID', 'Segment_ID', 'Instance_Timestamp', 'Instance_Category', 'Instance_Subcategory', 'Example_Note', 'Annotator_ID']
      : ['Child_ID', 'File_ID', 'Segment_ID', 'Instance_Timestamp', 'Instance_Category', 'Example_Note', 'Annotator_ID'];

    var rows = [];
    var warnings = [];
    instTier.points
      .slice()
      .sort(function (a, b) { return a.time - b.time; })
      .forEach(function (pt, n) {
        var pm = parseMark(pt.mark);
        var segId = findSegmentId(pt.time, segments);
        if (!segId) {
          warnings.push('Point at ' + secondsToTime(pt.time) + ' ("' + pt.mark +
            '") falls outside all segments — Segment_ID left blank.');
        }
        if (!pm.category) {
          warnings.push('Point at ' + secondsToTime(pt.time) +
            ' has an empty/odd label ("' + pt.mark + '") — Instance_Category left blank.');
        }
        var row = {
          Child_ID: segInfo.childId,
          File_ID: segInfo.fileId,
          Segment_ID: segId || '',
          Instance_Timestamp: secondsToTime(pt.time),
          Instance_Category: pm.category,
          Example_Note: pm.note,
          Annotator_ID: opts.annotatorId || ''
        };
        if (domain === 'A') row.Instance_Subcategory = '';
        rows.push(row);
      });

    return {
      domain: domain,
      tierName: instTier.name,
      sheetName: domain === 'A' ? 'SpeechLang_Instance'
        : domain === 'B' ? 'Cognitive_Instance'
        : 'Emotional_Context',
      rows: rows,
      warnings: warnings,
      columns: columns,
      nPoints: instTier.points.length,
      nSegments: segments.length
    };
  }

  return {
    timeToSeconds: timeToSeconds,
    secondsToTime: secondsToTime,
    parseTextGrid: parseTextGrid,
    parseMark: parseMark,
    findSegmentId: findSegmentId,
    normalizeSegments: normalizeSegments,
    convert: convert
  };
});

/* eslint-disable no-var */
(function (root, factory) {
  if (typeof module === 'object' && module.exports) {
    module.exports = factory();
  } else {
    root.StudentDupSplitter = factory();
  }
})(typeof self !== 'undefined' ? self : this, function () {
  'use strict';

  var BLANK_LABEL = '(ค่าว่าง)';
  var AREA_KEYWORDS = ['เขตพื้นที่', 'สพท', 'สพป', 'สพม', 'เขตการศึกษา', 'เขต'];
  var AFFIL_KEYWORDS = ['ชื่อสังกัด', 'สังกัด', 'ต้นสังกัด', 'หน่วยงาน'];
  var HEADER_HINT_KEYWORDS = [
    'เขตพื้นที่',
    'สังกัด',
    'สถานศึกษา',
    'โรงเรียน',
    'รหัส',
    'เลขประจำตัว',
    'ชื่อ',
    'นามสกุล',
    'สถานะ',
    'จังหวัด',
  ];

  function getLibs(provided) {
    var ExcelJS = (provided && provided.ExcelJS) || (typeof window !== 'undefined' && window.ExcelJS) || null;
    var JSZip = (provided && provided.JSZip) || (typeof window !== 'undefined' && window.JSZip) || null;
    if (!ExcelJS || !JSZip) {
      throw new Error('ไม่พบไลบรารี ExcelJS หรือ JSZip กรุณาโหลดหน้าเว็บใหม่อีกครั้ง');
    }
    return { ExcelJS: ExcelJS, JSZip: JSZip };
  }

  function colNumberToLetter(colNum) {
    var letter = '';
    var n = colNum;
    while (n > 0) {
      var rem = (n - 1) % 26;
      letter = String.fromCharCode(65 + rem) + letter;
      n = Math.floor((n - 1) / 26);
    }
    return letter;
  }

  function colLetterToNumber(letters) {
    var str = String(letters || '').toUpperCase().replace(/[^A-Z]/g, '');
    var num = 0;
    for (var i = 0; i < str.length; i++) {
      num = num * 26 + (str.charCodeAt(i) - 64);
    }
    return num;
  }

  function cellValueToString(val) {
    if (val === null || val === undefined) return '';
    if (typeof val === 'string') return val.trim();
    if (typeof val === 'number' || typeof val === 'boolean') return String(val).trim();
    if (val instanceof Date) {
      return val.toISOString().slice(0, 10);
    }
    if (typeof val === 'object') {
      if (Array.isArray(val.richText)) {
        return val.richText
          .map(function (part) {
            return part && part.text ? String(part.text) : '';
          })
          .join('')
          .trim();
      }
      if (val.result !== undefined && val.result !== null) {
        return cellValueToString(val.result);
      }
      if (val.text !== undefined && val.text !== null) {
        return String(val.text).trim();
      }
    }
    return '';
  }

  function sanitizeFilename(name, fallback) {
    var cleaned = String(name || '')
      .replace(/[\u0000-\u001f<>:"/\\|?*]/g, '_')
      .replace(/\s+/g, ' ')
      .trim()
      .replace(/[. ]+$/g, '');
    if (!cleaned) {
      cleaned = fallback || 'unnamed';
    }
    if (cleaned.length > 120) {
      cleaned = cleaned.slice(0, 120).trim();
    }
    return cleaned;
  }

  function makeUniqueFilenames(groups, prefix) {
    var used = Object.create(null);
    return groups.map(function (g) {
      var rawBase = (prefix ? prefix + '_' : '') + sanitizeFilename(g.label, 'ไม่ระบุ');
      var candidate = rawBase;
      var counter = 2;
      while (used[candidate.toLowerCase()]) {
        candidate = rawBase + '_' + counter;
        counter++;
      }
      used[candidate.toLowerCase()] = true;
      return candidate + '.xlsx';
    });
  }

  /**
   * Parse workbook.xml and workbook.xml.rels to map sheet names & 0-based order
   * to actual zip XML paths (e.g. xl/worksheets/sheet1.xml).
   */
  async function extractWorkbookXmlMeta(zip) {
    var workbookXmlFile = zip.file('xl/workbook.xml');
    var relsFile = zip.file('xl/_rels/workbook.xml.rels');
    var meta = {
      definedNamesXml: '',
      sheets: [], // [{ name, sheetId, rId, path }]
      sheetXmlByName: Object.create(null),
      sheetXmlByIndex: [],
    };
    if (!workbookXmlFile || !relsFile) return meta;

    var wbXml = await workbookXmlFile.async('string');
    var relsXml = await relsFile.async('string');

    // Extract <definedNames>...</definedNames> verbatim
    var dnMatch = wbXml.match(/<definedNames\b[^>]*>[\s\S]*?<\/definedNames>/);
    if (dnMatch) {
      meta.definedNamesXml = dnMatch[0];
    }

    // Parse relationships: rId -> Target
    var relMap = Object.create(null);
    var relRegex = /<Relationship\b([^>]+?)\/>/g;
    var relMatch;
    while ((relMatch = relRegex.exec(relsXml)) !== null) {
      var attrs = relMatch[1];
      var idM = attrs.match(/\bId="([^"]+)"/);
      var targetM = attrs.match(/\bTarget="([^"]+)"/);
      if (idM && targetM) {
        var target = targetM[1].replace(/^\/+/, '');
        if (!target.startsWith('xl/')) {
          target = 'xl/' + target.replace(/^(\.\.\/)+/, '');
        }
        relMap[idM[1]] = target;
      }
    }

    // Parse <sheet ... />
    var sheetRegex = /<sheet\b([^>]+?)\/?>/g;
    var sMatch;
    while ((sMatch = sheetRegex.exec(wbXml)) !== null) {
      var sAttrs = sMatch[1];
      var nameM = sAttrs.match(/\bname="([^"]+)"/);
      var rIdM = sAttrs.match(/\br:id="([^"]+)"/);
      var sheetIdM = sAttrs.match(/\bsheetId="([^"]+)"/);
      if (nameM && rIdM) {
        var name = decodeXmlEntities(nameM[1]);
        var path = relMap[rIdM[1]] || '';
        var info = {
          name: name,
          sheetId: sheetIdM ? sheetIdM[1] : '',
          rId: rIdM[1],
          path: path,
        };
        meta.sheets.push(info);
        if (path && zip.file(path)) {
          var xml = await zip.file(path).async('string');
          meta.sheetXmlByName[name] = xml;
          meta.sheetXmlByIndex.push(xml);
        } else {
          meta.sheetXmlByIndex.push('');
        }
      }
    }

    return meta;
  }

  function decodeXmlEntities(str) {
    return String(str)
      .replace(/&quot;/g, '"')
      .replace(/&apos;/g, "'")
      .replace(/&lt;/g, '<')
      .replace(/&gt;/g, '>')
      .replace(/&amp;/g, '&');
  }

  function extractDataValidationBlocks(sheetXml) {
    var result = {
      standardXml: '',
      x14ExtXml: '',
      dvCount: 0,
      dvColumns: [],
    };
    if (!sheetXml) return result;

    var colSet = Object.create(null);

    // Standard <dataValidations ...>...</dataValidations>
    var stdMatch = sheetXml.match(/<dataValidations\b[^>]*>[\s\S]*?<\/dataValidations>/);
    if (stdMatch) {
      result.standardXml = stdMatch[0];
      var ruleMatches = stdMatch[0].match(/<dataValidation\b/g);
      if (ruleMatches) result.dvCount += ruleMatches.length;

      var sqrefRegex = /\bsqref="([^"]+)"/g;
      var sm;
      while ((sm = sqrefRegex.exec(stdMatch[0])) !== null) {
        collectColumnsFromSqref(sm[1], colSet);
      }
    }

    // Extended <x14:dataValidations ...>...</x14:dataValidations> inside <extLst>
    var x14Match = sheetXml.match(/<x14:dataValidations\b[^>]*>[\s\S]*?<\/x14:dataValidations>/);
    if (x14Match) {
      // Capture its enclosing <ext ...>...</ext> so we can re-inject cleanly
      var extRegex = /<ext\b[^>]*>[\s\S]*?<x14:dataValidations\b[\s\S]*?<\/ext>/;
      var extM = sheetXml.match(extRegex);
      result.x14ExtXml = extM ? extM[0] : '';

      var x14Rules = x14Match[0].match(/<x14:dataValidation\b/g);
      if (x14Rules) result.dvCount += x14Rules.length;

      var xmSqrefRegex = /<xm:sqref>([^<]+)<\/xm:sqref>/g;
      var xm;
      while ((xm = xmSqrefRegex.exec(x14Match[0])) !== null) {
        collectColumnsFromSqref(xm[1], colSet);
      }
    }

    result.dvColumns = Object.keys(colSet).sort(function (a, b) {
      return colLetterToNumber(a) - colLetterToNumber(b);
    });
    return result;
  }

  function collectColumnsFromSqref(sqref, colSet) {
    String(sqref || '')
      .trim()
      .split(/\s+/)
      .forEach(function (part) {
        var m = part.match(/^\$?([A-Za-z]+)\$?\d*(?::\$?([A-Za-z]+)\$?\d*)?$/);
        if (!m) return;
        var startCol = colLetterToNumber(m[1]);
        var endCol = m[2] ? colLetterToNumber(m[2]) : startCol;
        if (startCol > 0 && endCol >= startCol && endCol - startCol <= 50) {
          for (var c = startCol; c <= endCol; c++) {
            colSet[colNumberToLetter(c)] = true;
          }
        } else if (startCol > 0) {
          colSet[colNumberToLetter(startCol)] = true;
        }
      });
  }

  /**
   * Remap a space-separated sqref string so data row references adjust to newLastRow.
   * E.g. "P2:P1500" with firstDataRow=2, newLastRow=42 -> "P2:P42".
   */
  function remapSqref(sqref, firstDataRow, newLastRow) {
    var effectiveLast = Math.max(firstDataRow, newLastRow);
    var parts = String(sqref || '')
      .trim()
      .split(/\s+/)
      .map(function (part) {
        var rangeMatch = part.match(/^(\$?[A-Za-z]+)(\$?\d+):(\$?[A-Za-z]+)(\$?\d+)$/);
        if (rangeMatch) {
          var c1 = rangeMatch[1];
          var r1Raw = rangeMatch[2];
          var c2 = rangeMatch[3];
          var r2Raw = rangeMatch[4];
          var r1 = parseInt(r1Raw.replace('$', ''), 10);
          var r2 = parseInt(r2Raw.replace('$', ''), 10);
          var r1Prefix = r1Raw.startsWith('$') ? '$' : '';
          var r2Prefix = r2Raw.startsWith('$') ? '$' : '';
          if (r2 >= firstDataRow) {
            var newR1 = r1 >= firstDataRow ? firstDataRow : r1;
            var newR2 = Math.max(newR1, effectiveLast);
            return c1 + r1Prefix + newR1 + ':' + c2 + r2Prefix + newR2;
          }
          return part;
        }

        // Single cell validation on a data row -> extend to full filtered data column
        var cellMatch = part.match(/^(\$?[A-Za-z]+)(\$?\d+)$/);
        if (cellMatch) {
          var col = cellMatch[1];
          var rowRaw = cellMatch[2];
          var row = parseInt(rowRaw.replace('$', ''), 10);
          var prefix = rowRaw.startsWith('$') ? '$' : '';
          if (row >= firstDataRow) {
            return col + prefix + firstDataRow + ':' + col + prefix + effectiveLast;
          }
        }
        return part;
      });
    return parts.join(' ');
  }

  function patchStandardDataValidationsXml(standardXml, firstDataRow, newLastRow) {
    if (!standardXml) return '';
    return standardXml.replace(/\bsqref="([^"]+)"/g, function (_, sqref) {
      return 'sqref="' + remapSqref(sqref, firstDataRow, newLastRow) + '"';
    });
  }

  function patchX14ExtXml(x14ExtXml, firstDataRow, newLastRow) {
    if (!x14ExtXml) return '';
    return x14ExtXml.replace(/<xm:sqref>([^<]+)<\/xm:sqref>/g, function (_, sqref) {
      return '<xm:sqref>' + remapSqref(sqref, firstDataRow, newLastRow) + '</xm:sqref>';
    });
  }

  /**
   * Insert XML element in valid OOXML worksheet sequence order.
   */
  function insertBeforeTags(sheetXml, fragment, stopTags) {
    var earliestIdx = -1;
    for (var i = 0; i < stopTags.length; i++) {
      var re = new RegExp('<' + stopTags[i] + '\\b');
      var m = re.exec(sheetXml);
      if (m && (earliestIdx === -1 || m.index < earliestIdx)) {
        earliestIdx = m.index;
      }
    }
    if (earliestIdx === -1) {
      earliestIdx = sheetXml.lastIndexOf('</worksheet>');
    }
    if (earliestIdx === -1) return sheetXml;
    return sheetXml.slice(0, earliestIdx) + fragment + sheetXml.slice(earliestIdx);
  }

  var FALLBACK_XMLNS = {
    x14: 'http://schemas.microsoft.com/office/spreadsheetml/2009/9/main',
    xm: 'http://schemas.microsoft.com/office/excel/2006/main',
    xr: 'http://schemas.microsoft.com/office/spreadsheetml/2014/revision',
    xr2: 'http://schemas.microsoft.com/office/spreadsheetml/2015/revision2',
    xr3: 'http://schemas.microsoft.com/office/spreadsheetml/2016/revision3',
    x14ac: 'http://schemas.microsoft.com/office/spreadsheetml/2009/9/ac',
    mc: 'http://schemas.openxmlformats.org/markup-compatibility/2006',
  };

  function extractXmlnsMap(xml, rootTagName) {
    var map = Object.create(null);
    if (!xml) return map;
    var rootMatch = xml.match(new RegExp('<' + rootTagName + '\\b[^>]*>'));
    if (!rootMatch) return map;
    var rootTag = rootMatch[0];
    var nsRegex = /\bxmlns:([a-zA-Z_][\w.-]*)="([^"]+)"/g;
    var m;
    while ((m = nsRegex.exec(rootTag)) !== null) {
      map[m[1]] = m[2];
    }
    return map;
  }

  function collectUsedPrefixes(fragment) {
    var prefixes = Object.create(null);
    if (!fragment) return prefixes;

    // Element tag prefixes: <prefix:tag
    var elemRegex = /<\/?([a-zA-Z_][\w.-]*):[a-zA-Z_][\w.-]*/g;
    var em;
    while ((em = elemRegex.exec(fragment)) !== null) {
      var ep = em[1];
      if (ep !== 'xmlns' && ep !== 'xml') {
        prefixes[ep] = true;
      }
    }

    // Attribute prefixes: prefix:attr=
    var attrRegex = /\s([a-zA-Z_][\w.-]*):[a-zA-Z_][\w.-]*=/g;
    var am;
    while ((am = attrRegex.exec(fragment)) !== null) {
      var ap = am[1];
      if (ap !== 'xmlns' && ap !== 'xml') {
        prefixes[ap] = true;
      }
    }

    return prefixes;
  }

  /**
   * Ensure every namespace prefix referenced in `fragments` is declared on the
   * output XML root tag (copying exact URIs from the original XML root tag).
   */
  function ensureNamespacesFromOriginal(targetXml, origXml, rootTagName, fragments) {
    var rootTagMatch = targetXml.match(new RegExp('<' + rootTagName + '\\b[^>]*>'));
    if (!rootTagMatch) return targetXml;

    var rootTag = rootTagMatch[0];
    var existingMap = extractXmlnsMap(targetXml, rootTagName);
    var origMap = extractXmlnsMap(origXml, rootTagName);
    var combinedFragments = fragments.filter(Boolean).join('\n');
    var used = collectUsedPrefixes(combinedFragments);

    // Track prefixes already declared locally inside the injected fragments
    var localNsRegex = /\bxmlns:([a-zA-Z_][\w.-]*)="[^"]+"/g;
    var localDeclared = Object.create(null);
    var lm;
    while ((lm = localNsRegex.exec(combinedFragments)) !== null) {
      localDeclared[lm[1]] = true;
    }

    var additions = [];
    Object.keys(used).forEach(function (prefix) {
      if (existingMap[prefix] || localDeclared[prefix]) return;
      var uri = origMap[prefix] || FALLBACK_XMLNS[prefix];
      if (uri) {
        additions.push('xmlns:' + prefix + '="' + uri + '"');
      }
    });

    if (additions.length === 0) return targetXml;

    var newRootTag = rootTag.replace(/(\s*\/?>)$/, ' ' + additions.join(' ') + '$1');
    return targetXml.replace(rootTag, function () {
      return newRootTag;
    });
  }

  /**
   * Patch generated XLSX zip buffer with lossless definedNames and dataValidations.
   */
  async function patchOutputXlsx(JSZip, outputBuffer, originalMeta, targetSheetName, firstDataRow, newLastRow) {
    var origSheetXml = originalMeta.sheetXmlByName[targetSheetName] || '';
    var dvInfo = extractDataValidationBlocks(origSheetXml);
    var hasDefinedNames = Boolean(originalMeta.definedNamesXml);
    var hasStdDv = Boolean(dvInfo.standardXml);
    var hasX14Dv = Boolean(dvInfo.x14ExtXml);

    if (!hasDefinedNames && !hasStdDv && !hasX14Dv) {
      return outputBuffer;
    }

    var outZip = await JSZip.loadAsync(outputBuffer);
    var outMeta = await extractWorkbookXmlMeta(outZip);

    // 1. Restore <definedNames> in xl/workbook.xml if original had them and output lost/altered them
    if (hasDefinedNames && outZip.file('xl/workbook.xml')) {
      var outWbXml = await outZip.file('xl/workbook.xml').async('string');
      if (/<definedNames\b[^>]*>[\s\S]*?<\/definedNames>/.test(outWbXml)) {
        // Keep original definedNames verbatim so StatusList / Thai references stay intact
        outWbXml = outWbXml.replace(
          /<definedNames\b[^>]*>[\s\S]*?<\/definedNames>/,
          function () {
            return originalMeta.definedNamesXml;
          }
        );
      } else {
        outWbXml = outWbXml.replace(
          /(<calcPr\b|<fileRecoveryPr\b|<extLst\b|<\/workbook>)/,
          function (match) {
            return originalMeta.definedNamesXml + match;
          }
        );
      }
      outZip.file('xl/workbook.xml', outWbXml);
    }

    // 2. Restore/patch <dataValidations> and x14 <ext> in the target worksheet XML
    var targetSheetMeta = outMeta.sheets.find(function (s) {
      return s.name === targetSheetName;
    });
    if (targetSheetMeta && targetSheetMeta.path && outZip.file(targetSheetMeta.path)) {
      var wsXml = await outZip.file(targetSheetMeta.path).async('string');
      var injectedFragments = [];

      if (hasStdDv) {
        var patchedStd = patchStandardDataValidationsXml(dvInfo.standardXml, firstDataRow, newLastRow);
        injectedFragments.push(patchedStd);
        if (/<dataValidations\b[^>]*>[\s\S]*?<\/dataValidations>/.test(wsXml)) {
          wsXml = wsXml.replace(
            /<dataValidations\b[^>]*>[\s\S]*?<\/dataValidations>/,
            function () {
              return patchedStd;
            }
          );
        } else {
          wsXml = insertBeforeTags(wsXml, patchedStd, [
            'hyperlinks',
            'printOptions',
            'pageMargins',
            'pageSetup',
            'headerFooter',
            'rowBreaks',
            'colBreaks',
            'drawing',
            'legacyDrawing',
            'tableParts',
            'extLst',
          ]);
        }
      }

      if (hasX14Dv) {
        var patchedExt = patchX14ExtXml(dvInfo.x14ExtXml, firstDataRow, newLastRow);
        injectedFragments.push(patchedExt);

        if (/<x14:dataValidations\b/.test(wsXml)) {
          wsXml = wsXml.replace(
            /<ext\b[^>]*>[\s\S]*?<x14:dataValidations\b[\s\S]*?<\/ext>/,
            function () {
              return patchedExt;
            }
          );
        } else if (/<extLst\b[^>]*>/.test(wsXml)) {
          wsXml = wsXml.replace(/<\/extLst>/, function () {
            return patchedExt + '</extLst>';
          });
        } else {
          wsXml = insertBeforeTags(wsXml, '<extLst>' + patchedExt + '</extLst>', []);
        }
      }

      // Copy every missing xmlns declaration used in injected fragments (e.g. xr, x14, xm, x14ac, mc)
      // from the original <worksheet> root tag so Excel never reports "XML Undeclared prefix".
      if (injectedFragments.length > 0) {
        wsXml = ensureNamespacesFromOriginal(wsXml, origSheetXml, 'worksheet', injectedFragments);
      }

      outZip.file(targetSheetMeta.path, wsXml);
    }

    return outZip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
  }

  function detectHeaderRow(worksheet) {
    var defaultRow = (worksheet.rowCount || 0) >= 2 ? 2 : 1;
    var maxScan = Math.min(15, worksheet.rowCount || 1);
    var bestRow = defaultRow;
    var bestScore = -1;

    for (var r = 1; r <= maxScan; r++) {
      var row = worksheet.getRow(r);
      var nonEmpty = 0;
      var keywordHits = 0;
      row.eachCell({ includeEmpty: false }, function (cell) {
        // Skip merged slave cells so a merged title banner on row 1 is not counted as multiple headers
        if (cell.isMerged && cell.master && cell.master.address !== cell.address) return;
        var text = cellValueToString(cell.value);
        if (!text) return;
        nonEmpty++;
        for (var k = 0; k < HEADER_HINT_KEYWORDS.length; k++) {
          if (text.indexOf(HEADER_HINT_KEYWORDS[k]) !== -1) {
            keywordHits++;
            break;
          }
        }
      });
      var score = keywordHits * 10 + nonEmpty + (r === 2 ? 1 : 0);
      if (nonEmpty >= 2 && score > bestScore) {
        bestScore = score;
        bestRow = r;
      }
    }
    return bestRow;
  }

  function getSheetColumns(worksheet, headerRow) {
    var maxCol = Math.max(worksheet.columnCount || 0, worksheet.actualColumnCount || 0);
    var row = worksheet.getRow(headerRow);
    row.eachCell({ includeEmpty: false }, function (_, colNum) {
      if (colNum > maxCol) maxCol = colNum;
    });

    var cols = [];
    for (var c = 1; c <= maxCol; c++) {
      var letter = colNumberToLetter(c);
      var headerText = cellValueToString(row.getCell(c).value);
      cols.push({
        index: c,
        letter: letter,
        header: headerText || '(ไม่มีชื่อหัวคอลัมน์)',
        rawHeader: headerText,
      });
    }
    return cols;
  }

  function autoDetectColumn(columns, keywords, fallbackIndex) {
    for (var k = 0; k < keywords.length; k++) {
      var kw = keywords[k];
      for (var i = 0; i < columns.length; i++) {
        if (columns[i].rawHeader && columns[i].rawHeader.indexOf(kw) !== -1) {
          return columns[i].index;
        }
      }
    }
    if (fallbackIndex && fallbackIndex <= columns.length) {
      return fallbackIndex;
    }
    return columns.length > 0 ? columns[0].index : 1;
  }

  /**
   * Analyze uploaded workbook and return metadata for UI.
   */
  async function inspectWorkbook(arrayBuffer, libs) {
    var resolved = getLibs(libs);
    var zip = await resolved.JSZip.loadAsync(arrayBuffer);
    var xmlMeta = await extractWorkbookXmlMeta(zip);

    var wb = new resolved.ExcelJS.Workbook();
    await wb.xlsx.load(arrayBuffer);

    var sheets = wb.worksheets.map(function (ws, idx) {
      var xml = xmlMeta.sheetXmlByName[ws.name] || xmlMeta.sheetXmlByIndex[idx] || '';
      var dvInfo = extractDataValidationBlocks(xml);
      var headerRow = detectHeaderRow(ws);
      var columns = getSheetColumns(ws, headerRow);
      return {
        index: idx,
        name: ws.name,
        rowCount: ws.rowCount || 0,
        columnCount: columns.length,
        headerRow: headerRow,
        columns: columns,
        dvCount: dvInfo.dvCount,
        dvColumns: dvInfo.dvColumns,
        suggestedAreaCol: autoDetectColumn(columns, AREA_KEYWORDS, 15),
        suggestedAffiliationCol: autoDetectColumn(columns, AFFIL_KEYWORDS, 8),
      };
    });

    var hasDefinedNames = Boolean(xmlMeta.definedNamesXml);
    var definedNameCount = hasDefinedNames
      ? (xmlMeta.definedNamesXml.match(/<definedName\b/g) || []).length
      : 0;

    return {
      sheets: sheets,
      defaultSheetIndex: 0,
      definedNameCount: definedNameCount,
      xmlMeta: xmlMeta,
    };
  }

  /**
   * Group rows in a chosen sheet/header/column.
   */
  async function analyzeGroups(arrayBuffer, options, libs) {
    var resolved = getLibs(libs);
    var wb = new resolved.ExcelJS.Workbook();
    await wb.xlsx.load(arrayBuffer);

    var ws = wb.worksheets[options.sheetIndex || 0];
    if (!ws) throw new Error('ไม่พบชีตที่เลือก');

    var headerRow = Number(options.headerRow) || 1;
    var splitCol = Number(options.splitCol) || 15;
    var columns = getSheetColumns(ws, headerRow);
    var totalDataRows = 0;
    var blankRows = 0;
    var counts = Object.create(null);

    for (var r = headerRow + 1; r <= ws.rowCount; r++) {
      var row = ws.getRow(r);
      // Skip completely empty trailing/spacer rows
      if (!rowHasAnyValue(row, columns.length)) continue;
      totalDataRows++;

      var rawVal = cellValueToString(row.getCell(splitCol).value);
      if (!rawVal) {
        blankRows++;
        continue;
      }
      counts[rawVal] = (counts[rawVal] || 0) + 1;
    }

    var groups = Object.keys(counts)
      .sort(function (a, b) {
        return a.localeCompare(b, 'th');
      })
      .map(function (label) {
        return {
          key: label,
          label: label,
          count: counts[label],
          isBlank: false,
        };
      });

    if (options.includeBlank && blankRows > 0) {
      groups.push({
        key: '__BLANK__',
        label: 'ไม่ระบุ' + (options.modeLabel ? options.modeLabel : 'ข้อมูล'),
        count: blankRows,
        isBlank: true,
      });
    }

    var filenames = makeUniqueFilenames(groups, options.filePrefix || '');
    groups.forEach(function (g, i) {
      g.filename = filenames[i];
    });

    return {
      columns: columns,
      totalDataRows: totalDataRows,
      blankRows: blankRows,
      groups: groups,
    };
  }

  function rowHasAnyValue(row, maxCol) {
    var limit = Math.max(maxCol || 0, row.cellCount || 0);
    for (var c = 1; c <= limit; c++) {
      var val = row.getCell(c).value;
      if (val !== null && val !== undefined && cellValueToString(val) !== '') {
        return true;
      }
    }
    return false;
  }

  function cloneStyle(style) {
    if (!style) return undefined;
    try {
      return JSON.parse(JSON.stringify(style));
    } catch (_) {
      return style;
    }
  }

  function copyCell(src, dst) {
    dst.value = src.value;
    if (src.style) {
      dst.style = cloneStyle(src.style);
    }
  }

  /**
   * Generate a single filtered .xlsx Uint8Array for one group key,
   * preserving styles, reference sheets, definedNames, and dataValidations.
   */
  async function generateSingleGroupFile(arrayBuffer, xmlMeta, options, libs) {
    var resolved = getLibs(libs);
    var wb = new resolved.ExcelJS.Workbook();
    await wb.xlsx.load(arrayBuffer);

    var targetSheetIndex = options.sheetIndex || 0;
    var ws = wb.worksheets[targetSheetIndex];
    if (!ws) throw new Error('ไม่พบชีตข้อมูลหลัก');

    var targetSheetName = ws.name;
    var headerRow = Number(options.headerRow) || 1;
    var splitCol = Number(options.splitCol) || 15;
    var maxCol = Math.max(ws.columnCount || 0, ws.actualColumnCount || 0);
    var originalRowCount = ws.rowCount || 0;
    var firstDataRow = headerRow + 1;
    var targetKey = options.groupKey;
    var isBlankGroup = targetKey === '__BLANK__';

    // Collect matching row numbers
    var matchedRows = [];
    for (var r = firstDataRow; r <= originalRowCount; r++) {
      var row = ws.getRow(r);
      if (!rowHasAnyValue(row, maxCol)) continue;
      var val = cellValueToString(row.getCell(splitCol).value);
      if (isBlankGroup ? !val : val === targetKey) {
        matchedRows.push(r);
      }
    }

    // Rewrite matched rows tightly starting at firstDataRow (keeps header rows & merged headers untouched)
    for (var idx = 0; idx < matchedRows.length; idx++) {
      var srcRowNum = matchedRows[idx];
      var dstRowNum = firstDataRow + idx;
      if (srcRowNum === dstRowNum) continue;

      var srcRow = ws.getRow(srcRowNum);
      var dstRow = ws.getRow(dstRowNum);
      dstRow.height = srcRow.height;

      for (var c = 1; c <= maxCol; c++) {
        copyCell(srcRow.getCell(c), dstRow.getCell(c));
      }
      dstRow.commit();
    }

    var newLastRow = firstDataRow + matchedRows.length - 1;
    if (originalRowCount > newLastRow) {
      var deleteStart = Math.max(firstDataRow, newLastRow + 1);
      // ExcelJS 4.x spliceRows can leave trailing empty rows in _rows; truncate directly
      if (Array.isArray(ws._rows)) {
        ws._rows.length = Math.max(headerRow, newLastRow);
      } else {
        var deleteCount = originalRowCount - deleteStart + 1;
        if (deleteCount > 0) {
          ws.spliceRows(deleteStart, deleteCount);
        }
      }
    }

    // Clear in-memory dataValidations before writeBuffer so ExcelJS does not emit
    // stale validation entries for deleted rows; patchOutputXlsx restores original XML losslessly.
    if (ws.dataValidations && ws.dataValidations.model) {
      ws.dataValidations.model = {};
    }

    // Adjust autoFilter range if present
    if (ws.autoFilter && typeof ws.autoFilter === 'object' && ws.autoFilter.from && ws.autoFilter.to) {
      ws.autoFilter = {
        from: ws.autoFilter.from,
        to: {
          row: Math.max(headerRow, newLastRow),
          column: ws.autoFilter.to.column,
        },
      };
    }

    // Optionally drop reference sheets (default keeps all reference sheets)
    if (options.keepRefSheets === false && wb.worksheets.length > 1) {
      var toRemove = wb.worksheets
        .filter(function (sheet) {
          return sheet.name !== targetSheetName;
        })
        .map(function (sheet) {
          return sheet.id;
        });
      toRemove.forEach(function (id) {
        wb.removeWorksheet(id);
      });
    }

    var rawBuffer = await wb.xlsx.writeBuffer();
    var patchedBuffer = await patchOutputXlsx(
      resolved.JSZip,
      rawBuffer,
      xmlMeta,
      targetSheetName,
      firstDataRow,
      Math.max(firstDataRow, newLastRow)
    );

    return {
      data: patchedBuffer,
      rowCount: matchedRows.length,
    };
  }

  /**
   * Build a ZIP archive containing multiple split .xlsx files.
   */
  async function generateZipBundle(arrayBuffer, xmlMeta, groups, options, onProgress, libs) {
    var resolved = getLibs(libs);
    var zip = new resolved.JSZip();
    var total = groups.length;

    for (var i = 0; i < total; i++) {
      var group = groups[i];
      if (typeof onProgress === 'function') {
        onProgress({ current: i + 1, total: total, label: group.label, filename: group.filename });
      }
      var result = await generateSingleGroupFile(
        arrayBuffer,
        xmlMeta,
        Object.assign({}, options, { groupKey: group.key }),
        resolved
      );
      zip.file(group.filename, result.data);
    }

    return zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
  }

  return {
    BLANK_LABEL: BLANK_LABEL,
    colNumberToLetter: colNumberToLetter,
    colLetterToNumber: colLetterToNumber,
    sanitizeFilename: sanitizeFilename,
    inspectWorkbook: inspectWorkbook,
    analyzeGroups: analyzeGroups,
    generateSingleGroupFile: generateSingleGroupFile,
    generateZipBundle: generateZipBundle,
    extractDataValidationBlocks: extractDataValidationBlocks,
    remapSqref: remapSqref,
  };
});

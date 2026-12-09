// Fake Google Docs and Slides for the Reportify tests.
//
// The shared mock only stubs DocumentApp (an empty body) and has no SlidesApp, so the tests install
// these two small fakes inside the add-on's VM. They model just what Reportify calls:
//   - Docs: Body/Header/Footer.replaceText(pattern, replacement) with the semantics of the real
//     method: the pattern is a Java/RE2 regular expression (the "(?i)" flag is honoured), and in the
//     replacement "\x" is a literal x and "$1" is a group reference. A replacement with a bare "$"
//     or a trailing "\" fails the way the real service does, which is what the add-on's escaping
//     has to prevent. Paragraph-level getChild/removeChild/appendParagraph for conditional sections.
//   - Slides: replaceAllText(find, replace, matchCase) is a LITERAL replacement, as in the real API.
// ASSUMPTION (documented in TESTING.md as a manual check): the real replaceText follows Java's
// Matcher.appendReplacement rules as described above. The fake cannot prove that for the real
// service; the manual checklist includes a run with "$1,200" and "C:\temp" in the data.
import { createAddonRuntime } from '../tools/gas-mock/index.mjs';

const FAKES = String.raw`
(function () {
  var docs = {};
  var decks = {};
  var seq = 0;

  function javaReplacement(replacement, match) {
    var out = '';
    for (var i = 0; i < replacement.length; i++) {
      var ch = replacement[i];
      if (ch === '\\') {
        i++;
        if (i >= replacement.length) throw new Error('character to be escaped is missing');
        out += replacement[i];
      } else if (ch === '$') {
        var digit = replacement[i + 1];
        if (digit === undefined || !/[0-9]/.test(digit)) throw new Error('Illegal group reference');
        i++;
        var group = match[Number(digit)];
        if (group === undefined && Number(digit) >= match.length) throw new Error('No group ' + digit);
        out += group === undefined ? '' : group;
      } else {
        out += ch;
      }
    }
    return out;
  }

  function toRegExp(pattern) {
    var flags = 'g';
    var source = String(pattern);
    if (source.indexOf('(?i)') === 0) { flags += 'i'; source = source.slice(4); }
    return new RegExp(source, flags);
  }

  function paragraph(text) {
    var p = { text: String(text) };
    p.getText = function () { return p.text; };
    p.setText = function (t) { p.text = String(t); return p; };
    return p;
  }

  function container(paragraphs) {
    var c = { paragraphs: paragraphs };
    c.getText = function () { return c.paragraphs.map(function (p) { return p.text; }).join('\n'); };
    c.replaceText = function (pattern, replacement) {
      var re = toRegExp(pattern);
      c.paragraphs.forEach(function (p) {
        p.text = p.text.replace(re, function () {
          var args = Array.prototype.slice.call(arguments);
          var groups = args.slice(0, args.findIndex(function (a) { return typeof a === 'number'; }));
          return javaReplacement(String(replacement), groups);
        });
      });
      return c;
    };
    c.getNumChildren = function () { return c.paragraphs.length; };
    c.getChild = function (i) { return c.paragraphs[i]; };
    c.removeChild = function (child) {
      if (c.paragraphs.length <= 1) throw new Error('Cannot remove the last paragraph');
      var i = c.paragraphs.indexOf(child);
      if (i === -1) throw new Error('Not a child of this body');
      c.paragraphs.splice(i, 1);
    };
    c.appendParagraph = function (t) { var p = paragraph(t); c.paragraphs.push(p); return p; };
    return c;
  }

  function docView(id) {
    var d = docs[id];
    if (!d) throw new Error('Document is missing (perhaps it was deleted, or you don\'t have read access?)');
    return {
      getId: function () { return id; },
      getUrl: function () { return 'https://docs.google.com/document/d/' + id + '/edit'; },
      getBody: function () { return d.body; },
      getHeader: function () { return d.header; },
      getFooter: function () { return d.footer; },
      saveAndClose: function () { d.saved = true; },
    };
  }

  function shape(text) {
    var s = { text: String(text) };
    s.getText = function () { return { asString: function () { return s.text; } }; };
    return s;
  }

  function slide(texts) {
    var sl = { shapes: texts.map(shape), removed: false };
    sl.getShapes = function () { return sl.shapes; };
    sl.getTables = function () { return []; };
    sl.replaceAllText = function (find, replacement, matchCase) {
      var n = 0;
      sl.shapes.forEach(function (s) {
        var parts = s.text.split(find);
        n += parts.length - 1;
        s.text = parts.join(replacement);
      });
      return n;
    };
    sl.remove = function () { sl.removed = true; };
    return sl;
  }

  function deckView(id) {
    var d = decks[id];
    if (!d) throw new Error('Presentation is missing (perhaps it was deleted, or you don\'t have read access?)');
    return {
      getId: function () { return id; },
      getUrl: function () { return 'https://docs.google.com/presentation/d/' + id + '/edit'; },
      getSlides: function () { return d.slides.filter(function (s) { return !s.removed; }); },
      replaceAllText: function (find, replacement, matchCase) {
        var n = 0;
        d.slides.forEach(function (s) { if (!s.removed) n += s.replaceAllText(find, replacement, matchCase); });
        return n;
      },
      saveAndClose: function () { d.saved = true; },
    };
  }

  globalThis.DocumentApp = { openById: docView };
  globalThis.SlidesApp = { openById: deckView };

  // Test helpers: create a template file in Drive and its content in the fake service. The file is
  // the user's own (made through the full DriveApp), so the drive.file model below never treats it
  // as a file Reportify created: Reportify can open it only once it is picked.
  function userDrive() { return globalThis.__fullDriveApp || DriveApp; }
  globalThis.__fakeDoc = function (name, paragraphs, header, footer) {
    var file = userDrive().createFile(name, 'doc', 'application/vnd.google-apps.document');
    docs[file.getId()] = {
      body: container(paragraphs.map(paragraph)),
      header: header === undefined ? null : container([paragraph(header)]),
      footer: footer === undefined ? null : container([paragraph(footer)]),
    };
    return file.getId();
  };
  globalThis.__fakeDeck = function (name, slideTexts) {
    var file = userDrive().createFile(name, 'deck', 'application/vnd.google-apps.presentation');
    decks[file.getId()] = { slides: slideTexts.map(slide) };
    return file.getId();
  };
  // A copy made by makeCopy shares nothing with its source: clone the content when it is opened.
  var realOpenDoc = globalThis.DocumentApp.openById;
  var realOpenDeck = globalThis.SlidesApp.openById;
  var cloneTracker = {};
  globalThis.__cloneFromTemplate = function (copyId, templateId) {
    if (docs[templateId]) {
      var src = docs[templateId];
      docs[copyId] = {
        body: container(src.body.paragraphs.map(function (p) { return paragraph(p.text); })),
        header: src.header ? container(src.header.paragraphs.map(function (p) { return paragraph(p.text); })) : null,
        footer: src.footer ? container(src.footer.paragraphs.map(function (p) { return paragraph(p.text); })) : null,
      };
    } else if (decks[templateId]) {
      decks[copyId] = { slides: decks[templateId].slides.map(function (s) { return slide(s.shapes.map(function (x) { return x.text; })); }) };
    }
  };
  globalThis.__docText = function (id) {
    var d = docs[id];
    return { body: d.body.getText(), header: d.header ? d.header.getText() : null, footer: d.footer ? d.footer.getText() : null, saved: !!d.saved };
  };
  globalThis.__deckText = function (id) {
    return decks[id].slides.filter(function (s) { return !s.removed; }).map(function (s) { return s.shapes.map(function (x) { return x.text; }).join(' | '); });
  };
})();
`;

export function createReportifyRuntime(src, options) {
  const rt = createAddonRuntime(src, options);
  rt.eval(FAKES);
  // makeCopy in the mock copies the Drive record only: copy the fake content as well, by wrapping
  // DriveApp.getFileById so a copy opened for the first time clones its template.
  rt.eval(String.raw`
    (function () {
      var copies = {};
      var origGet = DriveApp.getFileById.bind(DriveApp);
      var parentOf = {};
      var origFile = origGet;
      DriveApp.getFileById = function (id) {
        var file = origFile(id);
        var realCopy = file.makeCopy.bind(file);
        file.makeCopy = function () {
          var copy = realCopy.apply(null, arguments);
          __cloneFromTemplate(copy.getId(), id);
          return copy;
        };
        return file;
      };
    })();
  `);
  return rt;
}

/**
 * Puts a model of the drive.file scope in front of the mock's DriveApp, which can open everything.
 * getFileById/getFolderById open only files the user picked in Google's file picker (pick(ids)) and
 * the files and folders the script created itself (createFolder, createFile, makeCopy); anything
 * else fails with Drive's own message, as it does under drive.file. Calls that list or search Drive
 * are refused and recorded (violations()). Every DriveApp call and every call on a file or folder
 * is logged (calls(): ['DriveApp.getFileById', id], ['item.makeCopy', fileId], ...) so a test can
 * check what Reportify asked of Drive and in which order. The template files the tests make
 * (makeDoc/makeDeck) are the user's own files: Reportify can open them only once they are picked.
 * DocumentApp and SlidesApp (the documents and presentations scopes) are not restricted.
 * Adapted from FileFlow's restrictToPickedItems.
 */
export function restrictToPickedFiles(rt) {
  rt.eval(`(function (full) {
    var NO_ACCESS = 'No item with the given ID could be found. Or perhaps you do not have permission to access it.';
    var LISTING = ['getRootFolder', 'getFiles', 'getFolders', 'searchFiles', 'searchFolders', 'getFilesByName', 'getFoldersByName',
      'getFilesByType', 'getTrashedFiles', 'getTrashedFolders', 'continueFileIterator', 'continueFolderIterator'];
    var allowed = {};
    var violations = [];
    var calls = [];
    var targets = new WeakMap();
    function refuse(where) {
      violations.push(where);
      throw new Error(where + ' lists or searches Drive, which the drive.file scope does not allow.');
    }
    function unwrap(value) { return value && targets.has(value) ? targets.get(value) : value; }
    function describe(value) {
      if (typeof value === 'string') return value;
      if (value && targets.has(value)) return '[item ' + targets.get(value).getId() + ']';
      try { return JSON.stringify(value) === undefined ? String(value) : JSON.stringify(value); } catch (e) { return String(value); }
    }
    function allow(item) { allowed[item.getId()] = true; return wrap(item); }
    function iterator(it) {
      return { hasNext: function () { return it.hasNext(); }, next: function () { return wrap(it.next()); } };
    }
    function wrap(item) {
      var proxy = new Proxy(item, {
        get: function (target, key) {
          var value = target[key];
          if (typeof value !== 'function') return value;
          if (LISTING.indexOf(key) >= 0) return function () { refuse('Folder.' + String(key)); };
          if (key === 'getId') return function () { return target.getId(); };
          return function () {
            calls.push(['item.' + String(key), target.getId()].concat(Array.prototype.map.call(arguments, describe)));
            if (!allowed[target.getId()]) throw new Error(NO_ACCESS);
            var result = value.apply(target, Array.prototype.map.call(arguments, unwrap));
            if (key === 'createFolder' || key === 'createFile' || key === 'makeCopy') return allow(result);
            if (key === 'getParents') return iterator(result);
            return result === target ? proxy : result;
          };
        }
      });
      targets.set(proxy, item);
      return proxy;
    }
    var app = new Proxy(full, {
      get: function (target, key) {
        var value = target[key];
        if (typeof value !== 'function') return value;
        if (LISTING.indexOf(key) >= 0) return function () { refuse('DriveApp.' + String(key)); };
        return function () {
          var args = Array.prototype.slice.call(arguments);
          calls.push(['DriveApp.' + String(key)].concat(args.map(describe)));
          if (key === 'getFileById' || key === 'getFolderById') {
            if (typeof args[0] !== 'string' || !allowed[args[0]]) throw new Error(NO_ACCESS);
            return wrap(value.call(target, args[0]));
          }
          var result = value.apply(target, args.map(unwrap));
          if (key === 'createFolder' || key === 'createFile') return allow(result);
          return result;
        };
      }
    });
    globalThis.__fullDriveApp = full;
    globalThis.__driveFile = {
      pick: function (ids) { ids.forEach(function (id) { allowed[id] = true; }); },
      revoke: function (ids) { ids.forEach(function (id) { delete allowed[id]; }); },
      violations: violations,
      calls: calls
    };
    DriveApp = app;
  })(DriveApp)`);
  return {
    /** The user picks these files in Google's file picker: Reportify can open them from now on. */
    pick: ids => rt.eval(`__driveFile.pick(${JSON.stringify(ids)})`),
    revoke: ids => rt.eval(`__driveFile.revoke(${JSON.stringify(ids)})`),
    violations: () => JSON.parse(rt.eval('JSON.stringify(__driveFile.violations)')),
    calls: () => JSON.parse(rt.eval('JSON.stringify(__driveFile.calls)')),
  };
}

export const docText = (rt, id) => rt.eval(`__docText(${JSON.stringify(id)})`);
export const deckText = (rt, id) => rt.eval(`__deckText(${JSON.stringify(id)})`);
export const makeDoc = (rt, name, paragraphs, header, footer) =>
  rt.eval(`__fakeDoc(${JSON.stringify(name)}, ${JSON.stringify(paragraphs)}, ${JSON.stringify(header)}, ${JSON.stringify(footer)})`);
export const makeDeck = (rt, name, slides) => rt.eval(`__fakeDeck(${JSON.stringify(name)}, ${JSON.stringify(slides)})`);

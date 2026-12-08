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

  // Test helpers: create a template file in Drive and its content in the fake service.
  globalThis.__fakeDoc = function (name, paragraphs, header, footer) {
    var file = DriveApp.createFile(name, 'doc', 'application/vnd.google-apps.document');
    docs[file.getId()] = {
      body: container(paragraphs.map(paragraph)),
      header: header === undefined ? null : container([paragraph(header)]),
      footer: footer === undefined ? null : container([paragraph(footer)]),
    };
    return file.getId();
  };
  globalThis.__fakeDeck = function (name, slideTexts) {
    var file = DriveApp.createFile(name, 'deck', 'application/vnd.google-apps.presentation');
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

export const docText = (rt, id) => rt.eval(`__docText(${JSON.stringify(id)})`);
export const deckText = (rt, id) => rt.eval(`__deckText(${JSON.stringify(id)})`);
export const makeDoc = (rt, name, paragraphs, header, footer) =>
  rt.eval(`__fakeDoc(${JSON.stringify(name)}, ${JSON.stringify(paragraphs)}, ${JSON.stringify(header)}, ${JSON.stringify(footer)})`);
export const makeDeck = (rt, name, slides) => rt.eval(`__fakeDeck(${JSON.stringify(name)}, ${JSON.stringify(slides)})`);

// A small stand-in for Word's object model (Office.js), enough to run the panel's
// backend (addin/src/backend.js, word.js) in Node while one tab shows: the page
// (body XML), bookmarks, custom XML parts and settings.
//
// Every context.sync() is counted: each one is a round trip to Word, and round
// trips are what make tabs slow (in Word for Mac each costs 30-200 ms, almost
// whatever it carries; see scripts/bench.mjs for measuring in real Word).
//
// Like Word, a batch runs its actions in order and stops at the first that fails;
// what ran before stays done, and reads before it keep their values.

import { splitBody } from "../addin/src/ooxml.js";
import { findSdts } from "../addin/src/docx.js";

const SECT = `<w:sectPr><w:pgSz w:w="12240" w:h="15840"/></w:sectPr>`;
const NS_PKG = "http://schemas.microsoft.com/office/2006/xmlPackage";

const pkgOf = (content) =>
  `<pkg:package xmlns:pkg="${NS_PKG}"><pkg:part pkg:name="/word/document.xml"><pkg:xmlData><w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>${content}${SECT}</w:body></w:document></pkg:xmlData></pkg:part></pkg:package>`;

const BM = /<w:bookmarkStart\b[^>]*?w:id="([^"]*)"[^>]*?w:name="([^"]*)"[^>]*\/>/g;
// Ids are unique across fakes: word.js remembers parts by id between documents.
let nextId = 1;
const unesc = (s) => s.replace(/&lt;/g, "<").replace(/&gt;/g, ">").replace(/&quot;/g, '"').replace(/&apos;/g, "'").replace(/&amp;/g, "&");

/** Paragraph texts of body XML, joined like Word's body.text. */
export function textOf(content) {
  const paras = content.match(/<w:p\b[^>]*\/>|<w:p\b[\s\S]*?<\/w:p>/g) || [];
  return paras.map((p) => (p.match(/<w:t\b[^>]*>[^<]*/g) || []).map((t) => unesc(t.replace(/<w:t\b[^>]*>/, ""))).join("")).join("\r");
}

export const para = (text) => `<w:p><w:r><w:t xml:space="preserve">${text}</w:t></w:r></w:p>`;

export function createFakeWord({ content = "<w:p/>", settings = {} } = {}) {
  const state = {
    content, // the page: body XML without the section properties
    parts: new Map(), // id -> xml
    settings: new Map(Object.entries(settings)),
    selection: null,
    syncs: 0,
    settingsSaves: 0,
    repaginates: 0,
    spellingChecked: true,
    grammarChecked: true,
    // (action name, detail) -> true to make that action fail, like Word stopping halfway.
    // detail: the XML of a custom XML part being added.
    failOn: null,
  };

  const bookmarkNames = () => [...state.content.matchAll(BM)].map((m) => m[2]);
  const removeBookmark = (name) => {
    const m = [...state.content.matchAll(BM)].find((x) => x[2].toLowerCase() === name.toLowerCase());
    if (!m) return;
    state.content = state.content.replace(m[0], "").replace(new RegExp(`<w:bookmarkEnd\\b[^>]*?w:id="${m[1]}"[^>]*/>`), "");
  };

  class Ctx {
    constructor() {
      this.queue = [];
      const ctx = this;
      const act = (name, fn, detail) => ctx.queue.push({ name, fn, detail });
      const result = (name, fn) => {
        const r = {};
        act(name, () => (r.value = fn()));
        return r;
      };
      const range = (kind) => ({
        // "Start": the bookmarks at the very start of the page (before any text).
        getBookmarks: () =>
          result("Range.getBookmarks", () => {
            if (kind === "Whole") return bookmarkNames();
            const lead = /^(?:<w:bookmark(?:Start|End)\b[^>]*\/>)*/.exec(state.content)[0];
            return [...lead.matchAll(BM)].map((m) => m[2]);
          }),
        insertBookmark: (name) =>
          act("Range.insertBookmark", () => {
            removeBookmark(name);
            const id = nextId++;
            state.content = `<w:bookmarkStart w:id="${id}" w:name="${name}"/><w:bookmarkEnd w:id="${id}"/>` + state.content;
          }),
        select: () => act("Range.select", () => (state.selection = kind)),
        getOoxml: () => result("Range.getOoxml", () => pkgOf(state.content)),
        load(props) {
          const r = this;
          if (String(props).includes("text")) act("Range.load", () => (r.text = textOf(state.content)));
          return r;
        },
      });
      const body = {
        contentControls: {
          getFirstOrNullObject() {
            const c = { isNullObject: true, tag: "" };
            c.load = () => {
              act("ContentControl.load", () => {
                const first = findSdts(state.content)[0];
                c.isNullObject = !first;
                c.tag = first ? first.tag : "";
              });
              return c;
            };
            return c;
          },
          load() {
            const c = this;
            act("ContentControlCollection.load", () => {
              c.items = findSdts(state.content).map((s) => ({ tag: s.tag, title: "" }));
            });
            return c;
          },
        },
        load(props) {
          if (String(props).includes("text")) act("Body.load", () => (body.text = textOf(state.content)));
          return body;
        },
        getRange: (kind) => range(kind),
        getOoxml: () => result("Body.getOoxml", () => pkgOf(state.content)),
        clear: () => act("Body.clear", () => (state.content = "<w:p/>")),
        insertOoxml: (xml, where) =>
          act("Body.insertOoxml", () => {
            if (where !== "Replace") throw Object.assign(new Error("fake: only Replace"), { code: "NotImplemented" });
            const c = splitBody(xml).content;
            state.content = /<w:p\b|<w:tbl\b/.test(c) ? c : "<w:p/>";
            // Like real Word, inserting OOXML resets proofing state unless proofState is marked clean.
            const clean = /<w:proofState\b[^>]*w:spelling="clean"[^>]*w:grammar="clean"/.test(xml);
            state.spellingChecked = clean;
            state.grammarChecked = clean;
          }),
        insertParagraph: (text, where) =>
          act("Body.insertParagraph", () => (state.content = where === "Start" ? para(text) + state.content : state.content + para(text))),
      };
      const part = (id) => ({
        id,
        getXml: () =>
          result("CustomXmlPart.getXml", () => {
            if (!state.parts.has(id)) throw Object.assign(new Error("ItemNotFound"), { code: "ItemNotFound" });
            return state.parts.get(id);
          }),
        delete: () => act("CustomXmlPart.delete", () => state.parts.delete(id)),
        load() {},
      });
      const parts = {
        load() {
          act("CustomXmlPartCollection.load", () => {
            parts.items = [...state.parts].map(([id, xml]) => Object.assign(part(id), { namespaceUri: (/xmlns="([^"]*)"/.exec(xml) || [])[1] || "" }));
          });
          return parts;
        },
        add(xml) {
          const p = part(null);
          act(
            "CustomXmlPartCollection.add",
            () => {
              p.id = `{part-${nextId++}}`;
              state.parts.set(p.id, xml);
            },
            xml
          );
          return p;
        },
        getItem: (id) => part(id),
      };
      this.document = {
        body,
        customXmlParts: parts,
        deleteBookmark: (name) => act("Document.deleteBookmark", () => removeBookmark(name)),
        repaginate: () => act("Document.repaginate", () => state.repaginates++),
        get isSpellingChecked() {
          return state.spellingChecked;
        },
        set isSpellingChecked(v) {
          act("Document.isSpellingChecked", () => (state.spellingChecked = !!v));
        },
        get isGrammarChecked() {
          return state.grammarChecked;
        },
        set isGrammarChecked(v) {
          act("Document.isGrammarChecked", () => (state.grammarChecked = !!v));
        },
      };
    }
    async sync() {
      if (!this.queue.length) return;
      state.syncs++;
      const q = this.queue;
      this.queue = [];
      await new Promise((r) => setTimeout(r, 0)); // Word answers later
      for (const a of q) {
        if (state.failOn?.(a.name, a.detail)) {
          throw Object.assign(new Error(`fake Word: ${a.name} failed`), { code: "GeneralException" });
        }
        a.fn();
      }
    }
  }

  const Word = {
    run: async (fn) => {
      const c = new Ctx();
      const r = await fn(c);
      await c.sync();
      return r;
    },
  };
  const Office = {
    context: {
      platform: "Mac",
      requirements: { isSetSupported: () => true },
      document: {
        url: "",
        settings: {
          get: (k) => (state.settings.has(k) ? state.settings.get(k) : null),
          set: (k, v) => state.settings.set(k, v),
          saveAsync: (cb) => {
            state.settingsSaves++;
            setTimeout(cb, 0);
          },
        },
        addHandlerAsync() {},
      },
    },
    PlatformType: { Mac: "Mac" },
    EventType: { DocumentSelectionChanged: "documentSelectionChanged" },
  };
  return { Word, Office, state, bookmarkNames, text: () => textOf(state.content) };
}

// A minimal DOMParser for the add-in's own small XML (tab list and stored tabs),
// which is all word.js parses with it outside "Show all tabs".
export class MiniDOMParser {
  parseFromString(xml) {
    const root = /^\s*(?:<\?[^>]*\?>\s*)?<([\w:]+)([^>]*?)(\/?)>/.exec(xml);
    const attrs = (s) => {
      const out = new Map();
      for (const m of s.matchAll(/([\w:]+)="([^"]*)"/g)) out.set(m[1], unesc(m[2]));
      return out;
    };
    const el = (a, text = "") => ({ getAttribute: (n) => (a.has(n) ? a.get(n) : null), hasAttribute: (n) => a.has(n), textContent: text });
    const rootAttrs = attrs(root[2]);
    const inner = root[3] ? "" : xml.slice(root[0].length, xml.lastIndexOf("</"));
    const children = (name) => [...inner.matchAll(new RegExp(`<${name}\\b([^>]*?)\\/>`, "g"))].map((m) => el(attrs(m[1])));
    return {
      documentElement: el(rootAttrs, unesc(inner)),
      getElementsByTagNameNS: (_ns, name) => (name === "t" || name === "d" ? children(name) : []),
      getElementsByTagName: () => [],
    };
  }
}

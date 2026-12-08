/**
 * OOXML text extraction helpers (pure, namespace-agnostic).
 *
 * Word.js `paragraph.text` / `body.text` is revision-blind: when a paragraph
 * carries tracked changes, deleted text is inlined right next to its
 * replacement, interleaving old and new wording into unreadable word-salad
 * ("TheResults reassemblerare maps resultsmapped..."). These helpers walk the
 * OOXML directly and resolve revisions to their final ("accept-all") state:
 * w:t inside w:del / w:moveFrom containers is hidden, w:ins content is kept.
 *
 * Self-contained on purpose: test suites mock comment-extractor.js wholesale,
 * so importing from there would break under those mocks. DOMParser is
 * available in the add-in WebView and in Jest (jsdom).
 *
 * @module ooxml-text
 */

import { MATH_NS, mathTextState } from './ooxml-math.js';

const PKG_NS = 'http://schemas.microsoft.com/office/2006/xmlPackage';
const W_NS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';

/** Containers whose subtree is hidden in the final document view. */
const HIDDEN_CONTAINERS = new Set(['del', 'moveFrom']);
/** Field instructions (TOC etc.) — Word.js text excludes them; so do we. */
const SKIP_ELEMENTS = new Set(['instrText', 'proofErr']);

/** Legacy Symbol-font slots used by scientific Word documents. Unknown
 * fonts/slots retain their original code point rather than losing a character.
 * The OOXML node itself remains immutable during prose amendments. */
export function symbolText(element) {
    const font = element.getAttributeNS(W_NS, 'font') || element.getAttribute('w:font') || '';
    const hex = element.getAttributeNS(W_NS, 'char') || element.getAttribute('w:char') || '';
    if (!/^[0-9a-f]{4}$/i.test(hex)) return '\uFFFC';
    const code = parseInt(hex, 16);
    if (font.toLowerCase() === 'symbol') {
        const slot = code >= 0xF000 && code <= 0xF0FF ? code - 0xF000 : code;
        const scientific = { 0x61: 'α', 0x72: 'ρ', 0xB0: '°' };
        if (scientific[slot]) return scientific[slot];
    }
    return String.fromCharCode(code);
}

/**
 * Recursively collects visible text of one element in document order.
 *
 * @param {Element} node
 * @returns {string}
 */
function visibleText(node) {
    let text = '';
    for (const child of Array.from(node.childNodes || [])) {
        if (child.nodeType !== 1) continue;
        const element = /** @type {Element} */ (child);
        const name = element.localName;
        if (element.namespaceURI === MATH_NS && ['oMath', 'oMathPara'].includes(name)) {
            text += mathTextState(element).text;
            continue;
        }
        if (HIDDEN_CONTAINERS.has(name) || SKIP_ELEMENTS.has(name)) continue;
        if (name === 't') { text += element.textContent || ''; continue; }
        if (name === 'tab') { text += '\t'; continue; }
        if (name === 'br' || name === 'cr') { text += '\n'; continue; }
        if (name === 'noBreakHyphen') { text += '‑'; continue; }
        if (name === 'sym') { text += symbolText(element); continue; }
        text += visibleText(element);
    }
    return text;
}

let _domParser = null;
function getDomParser() {
    if (!_domParser) _domParser = new DOMParser();
    return _domParser;
}

/**
 * Extracts one `<pkg:part ...>...</pkg:part>` substring by its exact part name
 * without parsing the entire OPC flat-XML package (which frequently includes
 * 100-300 KB of styles/numbering/theme/font parts). Returns null on any
 * unexpected structure so callers fall back to full-package DOMParser.
 *
 * @param {string} ooxml
 * @param {string} partName
 * @returns {string|null}
 */
function slicePackagePart(ooxml, partName) {
    let searchFrom = 0;
    while (searchFrom < ooxml.length) {
        const nameIdx = ooxml.indexOf(partName, searchFrom);
        if (nameIdx < 0) return null;
        const quote = ooxml[nameIdx - 1];
        if ((quote === '"' || quote === "'") && ooxml[nameIdx + partName.length] === quote) {
            const tagStart = ooxml.lastIndexOf('<pkg:part', nameIdx);
            if (tagStart >= 0) {
                const openEnd = ooxml.indexOf('>', tagStart);
                if (openEnd >= nameIdx + partName.length && ooxml[openEnd - 1] !== '/') {
                    const closeTag = '</pkg:part>';
                    const closeIdx = ooxml.indexOf(closeTag, openEnd + 1);
                    if (closeIdx >= 0) return ooxml.slice(tagStart, closeIdx + closeTag.length);
                }
            }
        }
        searchFrom = nameIdx + partName.length;
    }
    return null;
}

/**
 * Builds a minimal `<pkg:package>` containing only `/word/document.xml` (and
 * `/word/_rels/document.xml.rels` when requested and hyperlinks are present)
 * while keeping the original `<pkg:package ...>` namespace declarations intact.
 *
 * @param {string} ooxml
 * @param {boolean} includeRelsIfHyperlink
 * @returns {string|null}
 */
function sliceDocumentPackage(ooxml, includeRelsIfHyperlink) {
    const pkgStart = ooxml.indexOf('<pkg:package');
    if (pkgStart < 0) return null;
    const pkgOpenEnd = ooxml.indexOf('>', pkgStart);
    if (pkgOpenEnd < 0 || ooxml[pkgOpenEnd - 1] === '/') return null;
    const docPart = slicePackagePart(ooxml, '/word/document.xml');
    if (!docPart) return null;
    const relsPart = includeRelsIfHyperlink && docPart.includes('hyperlink')
        ? slicePackagePart(ooxml, '/word/_rels/document.xml.rels')
        : null;
    return ooxml.slice(pkgStart, pkgOpenEnd + 1) + docPart + (relsPart || '') + '</pkg:package>';
}

function parseXmlDocument(xml) {
    let doc;
    try {
        doc = getDomParser().parseFromString(xml, 'text/xml');
    } catch {
        return null;
    }
    return doc.getElementsByTagName('parsererror').length > 0 ? null : doc;
}

function extractDocumentRoot(doc) {
    let parts = doc.getElementsByTagNameNS(PKG_NS, 'part');
    if (parts.length === 0) parts = doc.getElementsByTagName('pkg:part');
    for (const part of Array.from(parts)) {
        const name = part.getAttributeNS(PKG_NS, 'name')
            || part.getAttribute('pkg:name')
            || part.getAttribute('name')
            || '';
        if (name !== '/word/document.xml') continue;
        const xmlData = part.getElementsByTagNameNS(PKG_NS, 'xmlData')[0]
            || part.getElementsByTagName('pkg:xmlData')[0];
        if (xmlData) return xmlData;
    }
    return doc.documentElement || null;
}

/**
 * Parses OOXML and returns the root element to extract from: the
 * /word/document.xml part when the pkg:package wrapper is present (sibling
 * parts such as comments.xml also carry w:t and would pollute the result),
 * otherwise the document element itself.
 *
 * @param {string} ooxml
 * @param {{sliceParts?: boolean, includeRelsIfHyperlink?: boolean}} [options]
 * @returns {Element|null} null when the input is missing or unparseable
 */
export function documentPartRoot(ooxml, { sliceParts = false, includeRelsIfHyperlink = false } = {}) {
    if (!ooxml || typeof ooxml !== 'string') return null;
    if (sliceParts) {
        const sliced = sliceDocumentPackage(ooxml, includeRelsIfHyperlink);
        if (sliced) {
            const slicedDoc = parseXmlDocument(sliced);
            if (slicedDoc) {
                const slicedRoot = extractDocumentRoot(slicedDoc);
                if (slicedRoot && slicedRoot !== slicedDoc.documentElement) return slicedRoot;
            }
        }
    }
    const doc = parseXmlDocument(ooxml);
    if (!doc) return null;
    return extractDocumentRoot(doc);
}

/**
 * Finds the w:body element inside a parsed document part, falling back to
 * the root itself (a bare range fragment has no w:body wrapper).
 *
 * @param {Element} root
 * @returns {Element}
 */
function bodyOrRoot(root) {
    let bodies = root.getElementsByTagNameNS(W_NS, 'body');
    if (bodies.length === 0) bodies = root.getElementsByTagName('w:body');
    return bodies.length > 0 ? bodies[0] : root;
}

/**
 * Extracts the visible ("accept-all") text of an OOXML fragment — a range or
 * paragraph getOoxml() result, with or without the pkg:package wrapper.
 * Tracked deletions / move sources are hidden; insertions are kept.
 *
 * @param {string} ooxml
 * @returns {string|null} Final text (possibly ''), or null when the OOXML
 *   cannot be parsed — callers fall back to the Word.js text property then
 */
export function extractFinalTextFromOoxml(ooxml) {
    const root = documentPartRoot(ooxml, { sliceParts: true });
    if (!root) return null;
    return visibleText(root);
}

/**
 * Extracts the visible text of every TOP-LEVEL body paragraph, in document
 * order. Direct w:p children of w:body only — table-cell, SDT, and textbox
 * paragraphs are nested and therefore excluded, matching what Word.js
 * body.paragraphs enumerates. Callers should map the result onto
 * paragraphs.items by index and only trust it when the counts agree.
 *
 * @param {string} ooxml - body.getOoxml() result
 * @returns {string[]|null} One final-text string per top-level paragraph, or
 *   null when the OOXML cannot be parsed
 */
export function extractTopLevelParagraphTexts(ooxml) {
    const root = documentPartRoot(ooxml, { sliceParts: true });
    if (!root) return null;
    const body = bodyOrRoot(root);
    /** @type {Element[]} */
    const paragraphs = [];
    for (const child of Array.from(body.childNodes || [])) {
        if (child.nodeType !== 1) continue;
        const element = /** @type {Element} */ (child);
        if (element.localName === 'p') paragraphs.push(element);
    }
    return paragraphs.map(visibleText);
}

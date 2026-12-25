
/**
 * Document Parser Module
 *
 * Traverses the active Word document via Office.js API and returns a
 * structured, paragraph-indexed document model. Each paragraph carries
 * metadata (heading level, list info, table membership, token estimate)
 * needed by the chunker and downstream modules.
 *
 * Uses the batched load pattern from comment-extractor.js:
 *   1. Load paragraph items -> sync
 *   2. Load text + style properties -> sync
 *   3. Load list item details (if any) -> sync
 *   4. Check parentTableOrNullObject -> sync
 *   5. Build in-memory model, untrack proxy objects
 *
 * @module document-parser
 */

import { estimateTokenCount } from './comment-extractor.js';
import { NATIVE_PARAGRAPH_BATCH_SIZE, readNativeParagraphs } from './native-paragraph-reader.js';

/**
 * Extracts heading level from a built-in style name.
 * Returns 1-9 for Heading1-Heading9, 0 for non-heading styles.
 *
 * Pure function -- no Word API dependency.
 *
 * @param {string} styleBuiltIn - The Word built-in style name
 * @returns {number} Heading level (0 for non-headings)
 */
export function getHeadingLevel(styleBuiltIn) {
    if (!styleBuiltIn) return 0;
    const match = styleBuiltIn.match(/^Heading(\d)$/);
    return match ? parseInt(match[1], 10) : 0;
}

/**
 * Maps a custom Word style name to a heading level.
 * Handles common legal document template styles (e.g., TitleClause,
 * ScheduleTitleClause, HeadingLevel2, Part, Schedule, Annex).
 *
 * Pure function -- no Word API dependency.
 *
 * @param {string} styleName - The Word custom style name (paragraph.style)
 * @returns {number} Heading level (0 for non-headings)
 */
export function mapStyleToHeadingLevel(styleName) {
    if (!styleName) return 0;
    const s = styleName.toLowerCase();

    // Explicit numbered heading in style name (HeadingLevel1, HeadingLevel2)
    const m = s.match(/heading\D*(\d)/);
    if (m) return Math.min(parseInt(m[1], 10), 9);

    // Level 1: top-level structural elements
    if (/^(schedule|annex|appendix|exhibit)$/i.test(styleName.trim())) return 1;
    if (s === 'coversheettitle') return 1;

    // Level 3: sub-clauses within schedules
    if (s.includes('scheduletitle')) return 3;

    // Level 2: clause titles, parts, descriptive headings
    if (s === 'titleclause' || s === 'part') return 2;
    if (s.includes('descriptiveheading')) return 2;

    // Exclude body-text styles that contain "title" in the word "Untitled"
    if (s.includes('untitled')) return 0;

    // Catch-all: any style containing "heading" or "title" (not already matched)
    if (s.includes('heading') || s.includes('title')) return 2;

    return 0;
}

/**
 * Detects heading-like paragraphs from text content when neither built-in
 * heading styles nor custom styles are detected. Last-resort fallback.
 *
 * Detects patterns like:
 * - "ARTICLE I" / "ARTICLE 1" / "ARTICLE ONE" (level 1)
 * - "SCHEDULE 1" / "SCHEDULE A" / "ANNEX A" / "APPENDIX A" / "EXHIBIT A" (level 1)
 * - "PART 1" / "PART I" (level 1)
 * - "Section 1.1" / "Clause 1.1" (level 2)
 * - Short ALL-CAPS lines (< 80 chars, no period) treated as level 2
 *
 * Pure function -- no Word API dependency.
 *
 * @param {string} text - Paragraph text content
 * @returns {number} Inferred heading level (0 for non-headings)
 */
export function inferHeadingLevel(text) {
    if (!text) return 0;
    const trimmed = text.trim();
    if (trimmed.length === 0) return 0;

    // Level 1: ARTICLE / SCHEDULE / ANNEX / APPENDIX / EXHIBIT / PART
    if (/^(?:ARTICLE|SCHEDULE|ANNEX|APPENDIX|EXHIBIT|PART)\s+[\dIVXLCA]+\b/i.test(trimmed)) {
        return 1;
    }

    // Level 2: Section / Clause with numbering
    if (/^(?:Section|Clause)\s+\d/i.test(trimmed)) {
        return 2;
    }

    // Level 2: Short ALL-CAPS lines (likely section titles in legal docs)
    // Must be under 80 chars, all uppercase, no sentence-ending period
    if (trimmed.length <= 80 && trimmed === trimmed.toUpperCase() && /[A-Z]/.test(trimmed) && !trimmed.endsWith('.')) {
        // Exclude lines that are just numbers or punctuation
        if (/[A-Z]{2,}/.test(trimmed)) {
            return 2;
        }
    }

    return 0;
}

/**
 * @typedef {Object} ParsedParagraph
 * @property {number} index - Original paragraph index in document
 * @property {string} text - Paragraph text content
 * @property {number} headingLevel - 0 for normal, 1-9 for headings
 * @property {string} styleBuiltIn - Raw Word style name
 * @property {boolean} isListItem - Whether paragraph is a list item
 * @property {string|null} listString - List bullet/number string
 * @property {number} listLevel - List nesting level
 * @property {boolean} inTable - Whether paragraph is inside a table
 * @property {boolean} [protectedStructure] - Whether paragraph OOXML contains protected objects or structural revisions
 * @property {boolean} [fieldOnlyProtection] - Whether all protected structure in this paragraph is field/inline-SDT/equation-only
 * @property {string[]} [protectionReasons] - Diagnostic labels for non-field protected structures
 * @property {boolean} [uneditable] - True when protectedStructure cannot be safely edited in place
 * @property {Array<{start: number, end: number}>} [protectedSpans] - Immutable native field results in current text
 * @property {number} tokenEstimate - Estimated tokens (chars/4)
 */

/**
 * @typedef {Object} DocumentModel
 * @property {ParsedParagraph[]} paragraphs - Non-empty paragraphs and, for prose editing, table boundaries
 * @property {number} totalTokens - Sum of all paragraph token estimates
 */

/** Paragraphs read per sync; matches the addressable-edit snapshot batches. */
export const PARSE_BATCH_SIZE = NATIVE_PARAGRAPH_BATCH_SIZE;

async function readProseParagraphs(context, paragraphs, properties, signal) {
    const inTable = [];
    for (let start = 0; start < paragraphs.length; start += PARSE_BATCH_SIZE) {
        if (signal?.aborted) throw new DOMException('Document reading cancelled.', 'AbortError');
        const tables = paragraphs.slice(start, start + PARSE_BATCH_SIZE).map((paragraph) => {
            const table = paragraph.parentTableOrNullObject;
            table.load('isNullObject');
            return table;
        });
        await context.sync();
        inTable.push(...tables.map((table) => !table.isNullObject));
    }
    if (signal?.aborted) throw new DOMException('Document reading cancelled.', 'AbortError');
    const indexes = inTable.flatMap((inside, index) => inside ? [] : [index]);
    const records = await readNativeParagraphs(context, indexes.map((index) => paragraphs[index]), {
        properties, indexes, signal,
    });
    // Word for Mac can fail to export vertical-merge continuation cells.
    // The edit chunker needs table boundaries but never edits their contents.
    let proseIndex = 0;
    return inTable.map((inside) => inside ? { inTable: true, revisionState: null } : records[proseIndex++]);
}

/**
 * Parses the active Word document into a structured, paragraph-indexed model.
 *
 * Uses batched Word API loads:
 *   Sync 1: Load paragraph collection items
 *   Syncs 2..n: Per batch of PARSE_BATCH_SIZE paragraphs, load text/style/list
 *     flags, the revision-aware OOXML export and table membership. Each
 *     OOXML export is a full package, so queuing one per paragraph for the
 *     whole document in a single sync overwhelms Word on long documents
 *     (the failure the addressable-edit snapshot already batches around).
 *   Last sync: Load listItem details for list paragraphs (if any)
 *
 * Empty (whitespace-only) paragraphs are excluded. Prose editing retains
 * table positions as boundaries without exporting their paragraph content.
 *
 * @param {{signal?: AbortSignal, skipTableContent?: boolean}} [options]
 * @returns {Promise<DocumentModel>} The parsed document model
 */
export async function parseDocument({ signal, skipTableContent = false } = {}) {
    const model = { paragraphs: [], totalTokens: 0 };

    await Word.run(async (context) => {
        const paragraphs = context.document.body.paragraphs;
        paragraphs.load('items');
        await context.sync();

        const properties = 'text,style,styleBuiltIn,isListItem';
        const records = skipTableContent
            ? await readProseParagraphs(context, paragraphs.items, properties, signal)
            : await readNativeParagraphs(context, paragraphs.items, { properties, includeTable: true, signal });

        // Load list item details for list paragraphs
        const listParagraphs = [];
        for (const [index, para] of paragraphs.items.entries()) {
            if (records[index].revisionState && para.isListItem) {
                const li = para.listItemOrNullObject;
                li.load('level,listString');
                listParagraphs.push({ para, li });
            }
        }
        if (listParagraphs.length > 0) {
            await context.sync();
        }

        // Build in-memory model (no more sync calls)
        for (let i = 0; i < paragraphs.items.length; i++) {
            const para = paragraphs.items[i];
            const { revisionState, inTable } = records[i];
            const text = revisionState?.text || '';
            if (revisionState && !text.trim()) continue;
            const style = revisionState ? para.style || '' : '';
            const styleBuiltIn = revisionState ? para.styleBuiltIn || '' : '';

            let headingLevel = getHeadingLevel(styleBuiltIn);
            // Fallback chain for documents with custom styles:
            // 1. Map custom style name to heading level
            // 2. Infer from text patterns (ALL-CAPS, ARTICLE/SCHEDULE, etc.)
            if (headingLevel === 0) {
                headingLevel = mapStyleToHeadingLevel(style);
            }
            // Only infer from text if no custom style applied (Normal or empty);
            // styled paragraphs are already handled by the style-based detectors
            if (headingLevel === 0 && (!style || style === 'Normal')) {
                headingLevel = inferHeadingLevel(text);
            }
            const tokenEst = revisionState ? estimateTokenCount(text) : 0;

            const uneditable = Boolean(revisionState?.protectedStructure && !revisionState?.fieldOnlyProtection);
            const parsedPara = {
                index: i,
                text,
                revisionFingerprint: revisionState?.fingerprint ?? null,
                hasRevisions: revisionState?.hasRevisions ?? false,
                protectedStructure: revisionState?.protectedStructure ?? false,
                fieldOnlyProtection: revisionState?.fieldOnlyProtection ?? false,
                protectionReasons: revisionState?.protectionReasons || [],
                uneditable,
                protectedSpans: revisionState?.protectedSpans || [],
                headingLevel,
                style,
                styleBuiltIn,
                isListItem: revisionState ? para.isListItem : false,
                listString: null,
                listLevel: 0,
                inTable,
                tokenEstimate: tokenEst
            };

            model.paragraphs.push(parsedPara);
            model.totalTokens += tokenEst;
        }

        // Fill list item details
        for (const { para, li } of listParagraphs) {
            if (!li.isNullObject) {
                const idx = paragraphs.items.indexOf(para);
                const modelPara = model.paragraphs.find(p => p.index === idx);
                if (modelPara) {
                    modelPara.listString = li.listString;
                    modelPara.listLevel = li.level || 0;
                }
            }
        }

        // Untrack all proxy objects to free memory
        for (const para of paragraphs.items) {
            para.untrack();
        }
    });

    return model;
}

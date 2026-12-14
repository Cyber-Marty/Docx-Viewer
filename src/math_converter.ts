import * as crypto from 'crypto';
import * as fs from 'fs/promises';
import * as os from 'os';
import * as path from 'path';
import * as mammoth from 'mammoth';
import { DOMParser, XMLSerializer } from '@xmldom/xmldom';
import JSZip = require('jszip');

const odt2html: { toHTML(opts: { path: string }): Promise<string> } = require('odt2html');

const OMML_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/math';
const W_NS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const MATHML_NS = 'http://www.w3.org/1998/Math/MathML';
const TEXT_NS = 'urn:oasis:names:tc:opendocument:xmlns:text:1.0';
const DRAW_NS = 'urn:oasis:names:tc:opendocument:xmlns:drawing:1.0';
const XLINK_NS = 'http://www.w3.org/1999/xlink';

const ELEMENT_NODE = 1;
const TEXT_NODE = 3;
const CDATA_SECTION_NODE = 4;

/** Branded W3C MathML Core markup string starting with `<math` and ending with `</math>`. */
export type MathMlString = string & { readonly __brand: 'MathMlString' };

/** Branded per-conversion placeholder token safe against collisions and regex special chars. */
export type PlaceholderToken = string & { readonly __brand: 'PlaceholderToken' };

export type MathPlacement = 'inline' | 'block';

export interface ExtractedFormula {
    readonly token: PlaceholderToken;
    readonly placement: MathPlacement;
    readonly mathml: MathMlString;
}

type OmmlNodeHandler = (node: Element) => string;

interface MathStyleSpec {
    readonly upperBase?: number;
    readonly lowerBase?: number;
    readonly digitBase?: number;
    readonly exceptions?: Readonly<Record<string, string>>;
}

const TOKEN_PREFIX = 'DOCX_MATH_';
const TOKEN_SUFFIX = '_END';
const TOKEN_PATTERN = /^DOCX_MATH_[0-9a-f-]+_\d+_END$/;

function isMathMlString(value: string): value is MathMlString {
    return value.startsWith('<math') && value.endsWith('</math>');
}

function toMathMlString(value: string): MathMlString {
    if (!isMathMlString(value)) {
        throw new Error('Invalid MathML root element generated');
    }
    return value;
}

function isPlaceholderToken(value: string): value is PlaceholderToken {
    return TOKEN_PATTERN.test(value);
}

function createPlaceholderToken(uuid: string, index: number): PlaceholderToken {
    const candidate = `${TOKEN_PREFIX}${uuid}_${index}${TOKEN_SUFFIX}`;
    if (!isPlaceholderToken(candidate)) {
        throw new Error(`Invalid placeholder token format: ${candidate}`);
    }
    return candidate;
}

function isElementNode(node: Node | null | undefined): node is Element {
    return Boolean(node && node.nodeType === ELEMENT_NODE);
}

function isTextLikeNode(node: Node | null | undefined): boolean {
    return Boolean(node && (node.nodeType === TEXT_NODE || node.nodeType === CDATA_SECTION_NODE));
}

function getLocalName(node: Node): string {
    if ('localName' in node && typeof node.localName === 'string' && node.localName) {
        return node.localName;
    }
    const colonIndex = node.nodeName.indexOf(':');
    return colonIndex >= 0 ? node.nodeName.slice(colonIndex + 1) : node.nodeName;
}

function isOmmlElement(node: Node, expectedName?: string): node is Element {
    if (!isElementNode(node)) {
        return false;
    }
    const matchesNamespace = node.namespaceURI === OMML_NS || node.nodeName.startsWith('m:');
    if (!matchesNamespace) {
        return false;
    }
    return expectedName ? getLocalName(node) === expectedName : true;
}

function escapeXmlText(text: string): string {
    return text
        .replace(/&/g, '&amp;')
        .replace(/</g, '&lt;')
        .replace(/>/g, '&gt;');
}

function escapeXmlAttr(value: string): string {
    return escapeXmlText(value)
        .replace(/"/g, '&quot;')
        .replace(/'/g, '&#39;');
}

function createQuietXmlParser(onFatalError?: (message: string) => void): DOMParser {
    return new DOMParser({
        errorHandler: {
            warning: () => undefined,
            error: () => undefined,
            fatalError: (message: string) => {
                if (onFatalError) {
                    onFatalError(message);
                }
            }
        }
    });
}

function getElementChildren(parent: Node): Element[] {
    const result: Element[] = [];
    for (let child = parent.firstChild; child !== null; child = child.nextSibling) {
        if (isElementNode(child)) {
            result.push(child);
        }
    }
    return result;
}

function findOmmlChild(parent: Element, localName: string): Element | undefined {
    for (let child = parent.firstChild; child !== null; child = child.nextSibling) {
        if (isOmmlElement(child, localName)) {
            return child;
        }
    }
    return undefined;
}

function findOmmlChildren(parent: Element, localName: string): Element[] {
    const matches: Element[] = [];
    for (let child = parent.firstChild; child !== null; child = child.nextSibling) {
        if (isOmmlElement(child, localName)) {
            matches.push(child);
        }
    }
    return matches;
}

function readAttributeValue(element: Element, nsUri: string, localName: string, prefixedFallback?: string): string | null {
    const nsAttr = element.getAttributeNodeNS(nsUri, localName);
    if (nsAttr) {
        return nsAttr.value;
    }
    if (prefixedFallback) {
        const prefixedAttr = element.getAttributeNode(prefixedFallback);
        if (prefixedAttr) {
            return prefixedAttr.value;
        }
    }
    const plainAttr = element.getAttributeNode(localName);
    return plainAttr ? plainAttr.value : null;
}

function readOmmlVal(element: Element | undefined): string | null {
    if (!element) {
        return null;
    }
    return readAttributeValue(element, OMML_NS, 'val', 'm:val');
}

/**
 * OOXML boolean properties like `<m:grow/>`, `<m:nor/>`, `<m:degHide/>` default to `true` when `m:val` is omitted.
 */
function readOoxmlBool(element: Element | undefined): boolean {
    if (!element) {
        return false;
    }
    const raw = readOmmlVal(element);
    if (raw === null || raw === '') {
        return true;
    }
    const normalized = raw.trim().toLowerCase();
    return normalized !== '0' && normalized !== 'off' && normalized !== 'false';
}

// Chromium MathML Core honors only `mathvariant="normal"` and ignores `bold`, `script`, `double-struck`, `fraktur`, etc.
const SCRIPT_STYLE_MAP: Readonly<Record<string, MathStyleSpec>> = {
    'double-struck:p': {
        upperBase: 0x1d538,
        lowerBase: 0x1d552,
        digitBase: 0x1d7d8,
        exceptions: {
            C: '\u2102',
            H: '\u210d',
            N: '\u2115',
            P: '\u2119',
            Q: '\u211a',
            R: '\u211d',
            Z: '\u2124'
        }
    },
    'script:p': {
        upperBase: 0x1d49c,
        lowerBase: 0x1d4b6,
        exceptions: {
            B: '\u212c',
            E: '\u2130',
            F: '\u2131',
            H: '\u210b',
            I: '\u2110',
            L: '\u2112',
            M: '\u2133',
            R: '\u211b',
            e: '\u212f',
            g: '\u210a',
            o: '\u2134'
        }
    },
    'script:b': { upperBase: 0x1d4d0, lowerBase: 0x1d4ea },
    'script:bi': { upperBase: 0x1d4d0, lowerBase: 0x1d4ea },
    'fraktur:p': {
        upperBase: 0x1d504,
        lowerBase: 0x1d51e,
        exceptions: {
            C: '\u212d',
            H: '\u210c',
            I: '\u2111',
            R: '\u211c',
            Z: '\u2128'
        }
    },
    'fraktur:b': { upperBase: 0x1d56c, lowerBase: 0x1d586 },
    'fraktur:bi': { upperBase: 0x1d56c, lowerBase: 0x1d586 },
    'sans-serif:p': { upperBase: 0x1d5a0, lowerBase: 0x1d5ba, digitBase: 0x1d7e2 },
    'sans-serif:b': { upperBase: 0x1d5d4, lowerBase: 0x1d5ee, digitBase: 0x1d7ec },
    'sans-serif:i': { upperBase: 0x1d608, lowerBase: 0x1d622 },
    'sans-serif:bi': { upperBase: 0x1d63c, lowerBase: 0x1d656 },
    'monospace:p': { upperBase: 0x1d670, lowerBase: 0x1d68a, digitBase: 0x1d7f6 },
    'roman:b': { upperBase: 0x1d400, lowerBase: 0x1d41a, digitBase: 0x1d7ce },
    'roman:bi': { upperBase: 0x1d468, lowerBase: 0x1d482 },
    'roman:i': {
        upperBase: 0x1d434,
        lowerBase: 0x1d44e,
        exceptions: { h: '\u210e' }
    }
};

function resolveMathStyleSpec(scr: string | null, sty: string | null): MathStyleSpec | undefined {
    const normalizedScr = scr && scr !== '' ? scr : 'roman';
    const normalizedSty = sty && sty !== '' ? sty : 'p';
    if (normalizedScr === 'roman' && (normalizedSty === 'p' || !sty)) {
        return undefined;
    }
    return SCRIPT_STYLE_MAP[`${normalizedScr}:${normalizedSty}`]
        ?? SCRIPT_STYLE_MAP[`${normalizedScr}:p`];
}

function mapMathAlphanumeric(text: string, spec: MathStyleSpec): string {
    let out = '';
    for (const ch of text) {
        const mappedException = spec.exceptions?.[ch];
        if (mappedException) {
            out += mappedException;
            continue;
        }
        const code = ch.charCodeAt(0);
        if (ch.length === 1 && code >= 65 && code <= 90 && spec.upperBase !== undefined) {
            out += String.fromCodePoint(spec.upperBase + (code - 65));
        } else if (ch.length === 1 && code >= 97 && code <= 122 && spec.lowerBase !== undefined) {
            out += String.fromCodePoint(spec.lowerBase + (code - 97));
        } else if (ch.length === 1 && code >= 48 && code <= 57 && spec.digitBase !== undefined) {
            out += String.fromCodePoint(spec.digitBase + (code - 48));
        } else {
            out += ch;
        }
    }
    return out;
}

const ACCENT_GLYPH_MAP: Readonly<Record<string, string>> = {
    '\u0300': '`',
    '\u0301': '\u00b4',
    '\u0302': '\u02c6',
    '\u0303': '\u02dc',
    '\u0304': '\u00af',
    '\u0305': '\u00af',
    '\u0306': '\u02d8',
    '\u0307': '\u02d9',
    '\u0308': '\u00a8',
    '\u030a': '\u02da',
    '\u030c': '\u02c7',
    '\u20d0': '\u21bc',
    '\u20d1': '\u21c0',
    '\u20d6': '\u2190',
    '\u20d7': '\u2192',
    '\u20e1': '\u2194'
};

const OPERATOR_CHAR_RE = /^[+\-*/=<>!~|()[\]{},;:.?^_&#@\\'\u00ac\u00b1\u00b7\u00d7\u00f7\u2013-\u2014\u2020-\u2022\u2026\u2032-\u2037\u2061-\u2064\u2190-\u21ff\u2200-\u221d\u221f-\u22ff\u27c0-\u27ef\u27e8-\u27e9\u2980-\u29ff\u2a00-\u2aff\u3008-\u300b]$/;
const FENCE_OPERATOR_RE = /^[()[\]{}|‖\u2308-\u230b\u27e8-\u27e9\u3008-\u300b]$/;
const DIGIT_CHAR_RE = /^[0-9]$/;
const WHITESPACE_CHAR_RE = /^\s$/;

function collectRunText(runNode: Element): string {
    let text = '';
    for (let child = runNode.firstChild; child !== null; child = child.nextSibling) {
        if (isElementNode(child)) {
            const name = getLocalName(child);
            if (name === 't') {
                text += child.textContent ?? '';
            }
        }
    }
    return text;
}

function renderRunTokens(
    rawText: string,
    options: { readonly nor: boolean; readonly scr: string | null; readonly sty: string | null }
): string[] {
    // Word and Pandoc emit standalone zero-width spaces around delimiters and n-ary operands.
    const cleanText = rawText.replace(/\u200b/g, '');
    if (cleanText === '') {
        return [];
    }

    if (options.nor) {
        return [`<mtext>${escapeXmlText(cleanText)}</mtext>`];
    }

    const styleSpec = resolveMathStyleSpec(options.scr, options.sty);
    const shouldMarkUprightSingleChar = options.sty === 'p' && !styleSpec;

    const chars = Array.from(cleanText);
    const chunks: string[] = [];
    let idx = 0;

    while (idx < chars.length) {
        const ch = chars[idx];
        if (WHITESPACE_CHAR_RE.test(ch)) {
            idx++;
            continue;
        }

        if (DIGIT_CHAR_RE.test(ch)) {
            let num = ch;
            idx++;
            while (
                idx < chars.length
                && (DIGIT_CHAR_RE.test(chars[idx])
                    || (chars[idx] === '.' && idx + 1 < chars.length && DIGIT_CHAR_RE.test(chars[idx + 1])))
            ) {
                num += chars[idx];
                idx++;
            }
            const styledNum = styleSpec ? mapMathAlphanumeric(num, styleSpec) : num;
            chunks.push(`<mn>${escapeXmlText(styledNum)}</mn>`);
            continue;
        }

        if (OPERATOR_CHAR_RE.test(ch)) {
            const stretchyAttr = FENCE_OPERATOR_RE.test(ch) ? ' stretchy="false"' : '';
            chunks.push(`<mo${stretchyAttr}>${escapeXmlText(ch)}</mo>`);
            idx++;
            continue;
        }

        let ident = ch;
        idx++;
        while (
            idx < chars.length
            && !WHITESPACE_CHAR_RE.test(chars[idx])
            && !DIGIT_CHAR_RE.test(chars[idx])
            && !OPERATOR_CHAR_RE.test(chars[idx])
        ) {
            ident += chars[idx];
            idx++;
        }

        const styledIdent = styleSpec ? mapMathAlphanumeric(ident, styleSpec) : ident;
        const uprightAttr = shouldMarkUprightSingleChar && Array.from(styledIdent).length === 1
            ? ' mathvariant="normal"'
            : '';
        chunks.push(`<mi${uprightAttr}>${escapeXmlText(styledIdent)}</mi>`);
    }

    return chunks;
}

function renderRunText(
    rawText: string,
    options: { readonly nor: boolean; readonly scr: string | null; readonly sty: string | null }
): string {
    return renderRunTokens(rawText, options).join('');
}

function readRunOptions(runNode: Element): { readonly nor: boolean; readonly scr: string | null; readonly sty: string | null } {
    const rPr = findOmmlChild(runNode, 'rPr');
    if (!rPr) {
        return { nor: false, scr: null, sty: null };
    }
    return {
        nor: readOoxmlBool(findOmmlChild(rPr, 'nor')),
        scr: readOmmlVal(findOmmlChild(rPr, 'scr')),
        sty: readOmmlVal(findOmmlChild(rPr, 'sty'))
    };
}

function convertOmmlRun(runNode: Element): string {
    return renderRunText(collectRunText(runNode), readRunOptions(runNode));
}

function convertOmmlChildrenList(parent: Element): string[] {
    const items: string[] = [];
    for (const child of getElementChildren(parent)) {
        if (!isOmmlElement(child)) {
            continue;
        }
        const localName = getLocalName(child);
        if (localName === 'r') {
            items.push(...renderRunTokens(collectRunText(child), readRunOptions(child)));
            continue;
        }
        const handler = OMML_HANDLERS[localName];
        const rendered = handler ? handler(child) : convertOmmlChildrenList(child).join('');
        if (rendered !== '') {
            items.push(rendered);
        }
    }
    return items;
}

function convertOmmlChildrenSequence(parent: Element | undefined): string {
    if (!parent) {
        return '';
    }
    return convertOmmlChildrenList(parent).join('');
}

function convertOmmlSlotAsSingleElement(slot: Element | undefined): string {
    if (!slot) {
        return '<mrow></mrow>';
    }
    const items = convertOmmlChildrenList(slot);
    if (items.length === 0) {
        return '<mrow></mrow>';
    }
    if (items.length === 1) {
        return items[0];
    }
    return `<mrow>${items.join('')}</mrow>`;
}

function convertFunctionName(fNameNode: Element | undefined): string {
    if (!fNameNode) {
        return '<mrow></mrow>';
    }
    const children = getElementChildren(fNameNode).filter((child) => isOmmlElement(child));
    const canMergePlainRuns = children.length > 0 && children.every((child) => {
        if (getLocalName(child) !== 'r') {
            return false;
        }
        const opts = readRunOptions(child);
        return !opts.nor && !opts.scr && (!opts.sty || opts.sty === 'p');
    });

    if (canMergePlainRuns) {
        const merged = children.map((child) => collectRunText(child)).join('').replace(/\u200b/g, '').trim();
        if (merged !== '') {
            return renderRunText(merged, { nor: false, scr: null, sty: 'p' });
        }
    }

    return convertOmmlSlotAsSingleElement(fNameNode);
}

function convertOmmlDelimiter(node: Element): string {
    const dPr = findOmmlChild(node, 'dPr');
    const begChrNode = dPr ? findOmmlChild(dPr, 'begChr') : undefined;
    const endChrNode = dPr ? findOmmlChild(dPr, 'endChr') : undefined;
    const sepChrNode = dPr ? findOmmlChild(dPr, 'sepChr') : undefined;
    const noGrow = readOoxmlBool(dPr ? findOmmlChild(dPr, 'noGrow') : undefined);
    const stretchy = noGrow ? 'false' : 'true';

    const begChr = begChrNode ? (readOmmlVal(begChrNode) ?? '') : '(';
    const endChr = endChrNode ? (readOmmlVal(endChrNode) ?? '') : ')';
    const sepChr = sepChrNode ? (readOmmlVal(sepChrNode) ?? '') : '|';

    const parts: string[] = [];
    if (begChr !== '') {
        parts.push(`<mo stretchy="${stretchy}">${escapeXmlText(begChr)}</mo>`);
    }

    const argNodes = findOmmlChildren(node, 'e');
    argNodes.forEach((argNode, index) => {
        if (index > 0 && sepChr !== '') {
            parts.push(`<mo stretchy="${stretchy}">${escapeXmlText(sepChr)}</mo>`);
        }
        const argContent = convertOmmlChildrenSequence(argNode);
        if (argContent !== '') {
            parts.push(argContent);
        }
    });

    if (endChr !== '') {
        parts.push(`<mo stretchy="${stretchy}">${escapeXmlText(endChr)}</mo>`);
    }

    return `<mrow>${parts.join('')}</mrow>`;
}

function convertOmmlNary(node: Element): string {
    const naryPr = findOmmlChild(node, 'naryPr');
    const rawChr = readOmmlVal(naryPr ? findOmmlChild(naryPr, 'chr') : undefined);
    const chr = rawChr && rawChr !== '' ? rawChr : '\u222b';
    const limLoc = readOmmlVal(naryPr ? findOmmlChild(naryPr, 'limLoc') : undefined) ?? 'undOvr';
    const subHide = readOoxmlBool(naryPr ? findOmmlChild(naryPr, 'subHide') : undefined);
    const supHide = readOoxmlBool(naryPr ? findOmmlChild(naryPr, 'supHide') : undefined);

    const subNode = findOmmlChild(node, 'sub');
    const supNode = findOmmlChild(node, 'sup');
    const subInner = !subHide && subNode ? convertOmmlChildrenSequence(subNode) : '';
    const supInner = !supHide && supNode ? convertOmmlChildrenSequence(supNode) : '';

    const hasSub = subInner !== '';
    const hasSup = supInner !== '';
    const subEl = hasSub ? convertOmmlSlotAsSingleElement(subNode) : '';
    const supEl = hasSup ? convertOmmlSlotAsSingleElement(supNode) : '';
    const op = `<mo largeop="true">${escapeXmlText(chr)}</mo>`;

    let naryOp: string;
    if (hasSub && hasSup) {
        naryOp = limLoc === 'subSup'
            ? `<msubsup>${op}${subEl}${supEl}</msubsup>`
            : `<munderover>${op}${subEl}${supEl}</munderover>`;
    } else if (hasSub) {
        naryOp = limLoc === 'subSup'
            ? `<msub>${op}${subEl}</msub>`
            : `<munder>${op}${subEl}</munder>`;
    } else if (hasSup) {
        naryOp = limLoc === 'subSup'
            ? `<msup>${op}${supEl}</msup>`
            : `<mover>${op}${supEl}</mover>`;
    } else {
        naryOp = op;
    }

    const baseContent = convertOmmlChildrenSequence(findOmmlChild(node, 'e'));
    return baseContent !== '' ? `<mrow>${naryOp}${baseContent}</mrow>` : naryOp;
}

function convertOmmlEqArrayRow(rowElement: Element): string {
    const cells: string[] = [''];

    for (const child of getElementChildren(rowElement)) {
        if (!isOmmlElement(child)) {
            continue;
        }
        const localName = getLocalName(child);
        if (localName === 'r') {
            const opts = readRunOptions(child);
            const rawText = collectRunText(child);
            if (!opts.nor && rawText.includes('&')) {
                const segments = rawText.split('&');
                segments.forEach((segment, index) => {
                    if (index > 0) {
                        cells.push('');
                    }
                    cells[cells.length - 1] += renderRunText(segment, opts);
                });
                continue;
            }
        }
        const handler = OMML_HANDLERS[localName];
        const rendered = handler ? handler(child) : convertOmmlChildrenList(child).join('');
        cells[cells.length - 1] += rendered;
    }

    return `<mtr>${cells.map((cell) => `<mtd>${cell}</mtd>`).join('')}</mtr>`;
}

const OMML_HANDLERS: Readonly<Record<string, OmmlNodeHandler>> = {
    oMathPara: (node) => {
        const oMaths = findOmmlChildren(node, 'oMath');
        if (oMaths.length === 0) {
            return '';
        }
        if (oMaths.length === 1) {
            return convertOmmlChildrenSequence(oMaths[0]);
        }
        const rows = oMaths.map((mathNode) => `<mtr><mtd>${convertOmmlChildrenSequence(mathNode)}</mtd></mtr>`).join('');
        return `<mtable>${rows}</mtable>`;
    },
    oMath: (node) => convertOmmlChildrenSequence(node),
    r: (node) => convertOmmlRun(node),
    sSub: (node) => `<msub>${convertOmmlSlotAsSingleElement(findOmmlChild(node, 'e'))}${convertOmmlSlotAsSingleElement(findOmmlChild(node, 'sub'))}</msub>`,
    sSup: (node) => `<msup>${convertOmmlSlotAsSingleElement(findOmmlChild(node, 'e'))}${convertOmmlSlotAsSingleElement(findOmmlChild(node, 'sup'))}</msup>`,
    sSubSup: (node) => `<msubsup>${convertOmmlSlotAsSingleElement(findOmmlChild(node, 'e'))}${convertOmmlSlotAsSingleElement(findOmmlChild(node, 'sub'))}${convertOmmlSlotAsSingleElement(findOmmlChild(node, 'sup'))}</msubsup>`,
    sPre: (node) => `<mmultiscripts>${convertOmmlSlotAsSingleElement(findOmmlChild(node, 'e'))}<mprescripts/>${convertOmmlSlotAsSingleElement(findOmmlChild(node, 'sub'))}${convertOmmlSlotAsSingleElement(findOmmlChild(node, 'sup'))}</mmultiscripts>`,
    f: (node) => {
        const fPr = findOmmlChild(node, 'fPr');
        const type = readOmmlVal(fPr ? findOmmlChild(fPr, 'type') : undefined) ?? 'bar';
        const num = convertOmmlSlotAsSingleElement(findOmmlChild(node, 'num'));
        const den = convertOmmlSlotAsSingleElement(findOmmlChild(node, 'den'));
        if (type === 'skw' || type === 'lin') {
            return `<mrow>${num}<mo>/</mo>${den}</mrow>`;
        }
        if (type === 'noBar') {
            return `<mfrac linethickness="0">${num}${den}</mfrac>`;
        }
        return `<mfrac>${num}${den}</mfrac>`;
    },
    rad: (node) => {
        const radPr = findOmmlChild(node, 'radPr');
        const degHide = readOoxmlBool(radPr ? findOmmlChild(radPr, 'degHide') : undefined);
        const degNode = findOmmlChild(node, 'deg');
        const degInner = degNode ? convertOmmlChildrenSequence(degNode) : '';
        const base = convertOmmlSlotAsSingleElement(findOmmlChild(node, 'e'));
        if (degHide || degInner === '') {
            return `<msqrt>${base}</msqrt>`;
        }
        return `<mroot>${base}${convertOmmlSlotAsSingleElement(degNode)}</mroot>`;
    },
    nary: (node) => convertOmmlNary(node),
    d: (node) => convertOmmlDelimiter(node),
    func: (node) => `<mrow>${convertFunctionName(findOmmlChild(node, 'fName'))}<mo>&#x2061;</mo>${convertOmmlSlotAsSingleElement(findOmmlChild(node, 'e'))}</mrow>`,
    limLow: (node) => `<munder>${convertOmmlSlotAsSingleElement(findOmmlChild(node, 'e'))}${convertOmmlSlotAsSingleElement(findOmmlChild(node, 'lim'))}</munder>`,
    limUpp: (node) => `<mover>${convertOmmlSlotAsSingleElement(findOmmlChild(node, 'e'))}${convertOmmlSlotAsSingleElement(findOmmlChild(node, 'lim'))}</mover>`,
    acc: (node) => {
        const accPr = findOmmlChild(node, 'accPr');
        const rawChr = readOmmlVal(accPr ? findOmmlChild(accPr, 'chr') : undefined);
        const chr = rawChr && rawChr !== '' ? rawChr : '\u0302';
        const spacingGlyph = ACCENT_GLYPH_MAP[chr] ?? chr;
        return `<mover accent="true">${convertOmmlSlotAsSingleElement(findOmmlChild(node, 'e'))}<mo>${escapeXmlText(spacingGlyph)}</mo></mover>`;
    },
    bar: (node) => {
        const barPr = findOmmlChild(node, 'barPr');
        const pos = readOmmlVal(barPr ? findOmmlChild(barPr, 'pos') : undefined) ?? 'top';
        const base = convertOmmlSlotAsSingleElement(findOmmlChild(node, 'e'));
        return pos === 'bot'
            ? `<munder>${base}<mo>_</mo></munder>`
            : `<mover accent="true">${base}<mo>\u00af</mo></mover>`;
    },
    groupChr: (node) => {
        const groupChrPr = findOmmlChild(node, 'groupChrPr');
        const rawChr = readOmmlVal(groupChrPr ? findOmmlChild(groupChrPr, 'chr') : undefined);
        const chr = rawChr && rawChr !== '' ? rawChr : '\ufe38';
        const pos = readOmmlVal(groupChrPr ? findOmmlChild(groupChrPr, 'pos') : undefined) ?? 'bot';
        const base = convertOmmlSlotAsSingleElement(findOmmlChild(node, 'e'));
        const op = `<mo stretchy="true">${escapeXmlText(chr)}</mo>`;
        return pos === 'top' ? `<mover>${base}${op}</mover>` : `<munder>${base}${op}</munder>`;
    },
    borderBox: (node) => `<mrow style="border: 1px solid currentColor; padding: 0.12em 0.25em;">${convertOmmlChildrenSequence(findOmmlChild(node, 'e'))}</mrow>`,
    box: (node) => convertOmmlSlotAsSingleElement(findOmmlChild(node, 'e')),
    phant: (node) => `<mphantom>${convertOmmlChildrenSequence(findOmmlChild(node, 'e'))}</mphantom>`,
    m: (node) => {
        const rows = findOmmlChildren(node, 'mr').map((mrNode) => {
            const cells = findOmmlChildren(mrNode, 'e').map((eNode) => `<mtd>${convertOmmlChildrenSequence(eNode)}</mtd>`).join('');
            return `<mtr>${cells}</mtr>`;
        }).join('');
        return `<mtable>${rows}</mtable>`;
    },
    eqArr: (node) => {
        const rows = findOmmlChildren(node, 'e').map((rowNode) => convertOmmlEqArrayRow(rowNode)).join('');
        return `<mtable>${rows}</mtable>`;
    },
    e: (node) => convertOmmlChildrenSequence(node),
    num: (node) => convertOmmlChildrenSequence(node),
    den: (node) => convertOmmlChildrenSequence(node),
    sub: (node) => convertOmmlChildrenSequence(node),
    sup: (node) => convertOmmlChildrenSequence(node),
    deg: (node) => convertOmmlChildrenSequence(node),
    lim: (node) => convertOmmlChildrenSequence(node),
    fName: (node) => convertFunctionName(node),
    mr: (node) => `<mtr>${findOmmlChildren(node, 'e').map((eNode) => `<mtd>${convertOmmlChildrenSequence(eNode)}</mtd>`).join('')}</mtr>`,
    oMathParaPr: () => '',
    rPr: () => '',
    fPr: () => '',
    radPr: () => '',
    naryPr: () => '',
    dPr: () => '',
    funcPr: () => '',
    limLowPr: () => '',
    limUppPr: () => '',
    accPr: () => '',
    barPr: () => '',
    groupChrPr: () => '',
    borderBoxPr: () => '',
    boxPr: () => '',
    phantPr: () => '',
    mPr: () => '',
    eqArrPr: () => '',
    sSubPr: () => '',
    sSupPr: () => '',
    sSubSupPr: () => '',
    sPrePr: () => '',
    ctrlPr: () => '',
    argPr: () => '',
    mcs: () => ''
};

function convertOmmlRootElement(node: Element): { readonly placement: MathPlacement; readonly mathml: MathMlString } {
    const localName = getLocalName(node);
    const placement: MathPlacement = localName === 'oMathPara' ? 'block' : 'inline';
    const handler = OMML_HANDLERS[localName];
    const body = handler ? handler(node) : convertOmmlChildrenSequence(node);
    const displayAttr = placement === 'block' ? ' display="block"' : '';
    return {
        placement,
        mathml: toMathMlString(`<math xmlns="${MATHML_NS}"${displayAttr}>${body}</math>`)
    };
}

/**
 * Converts an OMML `<m:oMath>` or `<m:oMathPara>` XML snippet into a W3C MathML Core string.
 */
export function convertOmmlToMathMl(ommlXml: string): MathMlString {
    let parseFailed = false;
    const parser = createQuietXmlParser(() => {
        parseFailed = true;
    });
    const doc = parser.parseFromString(ommlXml, 'text/xml');
    if (parseFailed || !doc.documentElement) {
        return toMathMlString(`<math xmlns="${MATHML_NS}"></math>`);
    }
    return convertOmmlRootElement(doc.documentElement).mathml;
}

const ALLOWED_MATHML_ELEMENTS = new Set<string>([
    'math',
    'mrow',
    'mi',
    'mn',
    'mo',
    'ms',
    'mtext',
    'mspace',
    'mfrac',
    'msqrt',
    'mroot',
    'msub',
    'msup',
    'msubsup',
    'munder',
    'mover',
    'munderover',
    'mmultiscripts',
    'mprescripts',
    'none',
    'mtable',
    'mtr',
    'mtd',
    'mphantom',
    'mstyle',
    'mpadded',
    'merror',
    'mfenced'
]);

const DROPPED_SUBTREE_ELEMENTS = new Set<string>([
    'annotation',
    'annotation-xml',
    'script',
    'iframe',
    'img',
    'foreignobject',
    'svg',
    'style',
    'object',
    'embed'
]);

const ALLOWED_MATHML_ATTRS = new Set<string>([
    'display',
    'mathvariant',
    'mathsize',
    'mathcolor',
    'mathbackground',
    'dir',
    'displaystyle',
    'scriptlevel',
    'linethickness',
    'stretchy',
    'symmetric',
    'maxsize',
    'minsize',
    'largeop',
    'movablelimits',
    'accent',
    'lspace',
    'rspace',
    'fence',
    'separator',
    'width',
    'height',
    'depth',
    'voffset',
    'columnspan',
    'rowspan',
    'columnalign',
    'rowalign',
    'columnlines',
    'rowlines',
    'frame',
    'framespacing',
    'open',
    'close',
    'separators'
]);

function sanitizeMathMlAttributes(element: Element, tagName: string): string {
    const attrs: string[] = [];
    if (tagName === 'math') {
        attrs.push(`xmlns="${MATHML_NS}"`);
    }

    const attrList = element.attributes;
    for (let i = 0; i < attrList.length; i++) {
        const attr = attrList.item(i);
        if (!attr) {
            continue;
        }
        const colonIdx = attr.name.indexOf(':');
        const rawName = attr.localName || (colonIdx >= 0 ? attr.name.slice(colonIdx + 1) : attr.name);
        const attrName = rawName.toLowerCase();
        if (attrName === 'xmlns' || attrName.startsWith('xmlns:') || attrName.startsWith('on') || attrName === 'href') {
            continue;
        }
        if (tagName === 'math' && attrName === 'display') {
            const val = attr.value.trim().toLowerCase();
            if (val === 'block' || val === 'inline') {
                attrs.push(`display="${val}"`);
            }
            continue;
        }
        if (ALLOWED_MATHML_ATTRS.has(attrName)) {
            attrs.push(`${attrName}="${escapeXmlAttr(attr.value)}"`);
        }
    }

    return attrs.length > 0 ? ' ' + attrs.join(' ') : '';
}

function sanitizeMathMlNode(node: Node): string {
    if (isTextLikeNode(node)) {
        return escapeXmlText(node.nodeValue ?? '');
    }
    if (!isElementNode(node)) {
        return '';
    }

    const rawLocal = getLocalName(node);
    const localLower = rawLocal.toLowerCase();

    if (DROPPED_SUBTREE_ELEMENTS.has(localLower)) {
        return '';
    }

    // LibreOffice embeds StarMath source inside `<semantics><mrow>...</mrow><annotation>...</annotation></semantics>`.
    if (localLower === 'semantics') {
        let unwrapped = '';
        for (let child = node.firstChild; child !== null; child = child.nextSibling) {
            unwrapped += sanitizeMathMlNode(child);
        }
        return unwrapped;
    }

    if (!ALLOWED_MATHML_ELEMENTS.has(localLower)) {
        let fallback = '';
        for (let child = node.firstChild; child !== null; child = child.nextSibling) {
            fallback += sanitizeMathMlNode(child);
        }
        return fallback;
    }

    let inner = '';
    for (let child = node.firstChild; child !== null; child = child.nextSibling) {
        inner += sanitizeMathMlNode(child);
    }

    // Chromium MathML Core removed `<mfenced>`; normalize to `<mrow>` + stretchy `<mo>` delimiters.
    if (localLower === 'mfenced') {
        const openAttr = node.getAttributeNode('open');
        const closeAttr = node.getAttributeNode('close');
        const sepAttr = node.getAttributeNode('separators');
        const openChar = openAttr ? openAttr.value : '(';
        const closeChar = closeAttr ? closeAttr.value : ')';
        const sepChars = sepAttr ? Array.from(sepAttr.value.replace(/\s+/g, '')) : [','];
        const childElements = getElementChildren(node).map((child) => sanitizeMathMlNode(child)).filter((s) => s !== '');
        const parts: string[] = [];
        if (openChar !== '') {
            parts.push(`<mo stretchy="true">${escapeXmlText(openChar)}</mo>`);
        }
        childElements.forEach((childMarkup, index) => {
            if (index > 0 && sepChars.length > 0) {
                const sep = sepChars[Math.min(index - 1, sepChars.length - 1)];
                if (sep !== '') {
                    parts.push(`<mo>${escapeXmlText(sep)}</mo>`);
                }
            }
            parts.push(childMarkup);
        });
        if (closeChar !== '') {
            parts.push(`<mo stretchy="true">${escapeXmlText(closeChar)}</mo>`);
        }
        return `<mrow>${parts.join('')}</mrow>`;
    }

    const attrs = sanitizeMathMlAttributes(node, localLower);
    return `<${localLower}${attrs}>${inner}</${localLower}>`;
}

function findMathRootElement(doc: Document): Element | null {
    const root = doc.documentElement;
    if (!root) {
        return null;
    }
    if (getLocalName(root).toLowerCase() === 'math') {
        return root;
    }
    const stack: Element[] = getElementChildren(root);
    while (stack.length > 0) {
        const current = stack.shift();
        if (!current) {
            continue;
        }
        if (getLocalName(current).toLowerCase() === 'math') {
            return current;
        }
        stack.unshift(...getElementChildren(current));
    }
    return null;
}

/**
 * Parses and sanitizes untrusted MathML XML into safe W3C MathML Core markup.
 */
export function sanitizeMathMl(mathMlXml: string): MathMlString {
    let parseFailed = false;
    const parser = createQuietXmlParser(() => {
        parseFailed = true;
    });
    const doc = parser.parseFromString(mathMlXml, 'text/xml');
    if (parseFailed) {
        return toMathMlString(`<math xmlns="${MATHML_NS}"></math>`);
    }
    const mathRoot = findMathRootElement(doc);
    if (!mathRoot) {
        return toMathMlString(`<math xmlns="${MATHML_NS}"></math>`);
    }
    return toMathMlString(sanitizeMathMlNode(mathRoot));
}

function ensureBlockDisplayAttr(mathml: MathMlString): MathMlString {
    if (/^<math\b[^>]*\bdisplay="block"/i.test(mathml)) {
        return mathml;
    }
    if (/^<math\b[^>]*\bdisplay="inline"/i.test(mathml)) {
        return toMathMlString(mathml.replace(/^(<math\b[^>]*)\bdisplay="inline"/i, '$1display="block"'));
    }
    return toMathMlString(mathml.replace(/^<math\b/, '<math display="block"'));
}

function renderExtractedFormula(formula: ExtractedFormula): string {
    return formula.placement === 'block'
        ? ensureBlockDisplayAttr(formula.mathml)
        : formula.mathml;
}

function replaceFormulaTokens(html: string, formulaMap: ReadonlyMap<string, ExtractedFormula>): string {
    if (formulaMap.size === 0) {
        return html;
    }
    // Function replacer avoids JS `$&` / `$1` interpretation when formulas contain `$` signs.
    return html.replace(/DOCX_MATH_[0-9a-f-]+_\d+_END/g, (matched) => {
        const formula = formulaMap.get(matched);
        return formula ? renderExtractedFormula(formula) : matched;
    });
}

function isBlockContainerParent(parent: Node | null): boolean {
    if (!isElementNode(parent)) {
        return false;
    }
    const name = getLocalName(parent);
    return name === 'body'
        || name === 'tc'
        || name === 'txbxContent'
        || name === 'sdtContent'
        || name === 'footnote'
        || name === 'endnote'
        || name === 'hdr'
        || name === 'ftr'
        || name === 'comment';
}

function collectDocxMathTargets(root: Element): Element[] {
    const targets: Element[] = [];

    const walk = (element: Element): void => {
        if (isOmmlElement(element, 'oMathPara') || isOmmlElement(element, 'oMath')) {
            targets.push(element);
            return;
        }
        for (const child of getElementChildren(element)) {
            walk(child);
        }
    };

    walk(root);
    return targets;
}

function createWordPlaceholderNode(doc: Document, parent: Node | null, token: PlaceholderToken): Element {
    const textNode = doc.createTextNode(token);
    const tEl = doc.createElementNS(W_NS, 'w:t');
    tEl.appendChild(textNode);

    if (isElementNode(parent) && getLocalName(parent) === 'r') {
        return tEl;
    }

    const rEl = doc.createElementNS(W_NS, 'w:r');
    rEl.appendChild(tEl);

    if (isBlockContainerParent(parent)) {
        const pEl = doc.createElementNS(W_NS, 'w:p');
        pEl.appendChild(rEl);
        return pEl;
    }

    return rEl;
}

/**
 * Converts a `.docx` buffer to HTML with native HTML5 MathML rendering for OMML equations.
 */
export async function convertDocxBufferToHtml(buffer: Buffer): Promise<string> {
    const zip = await JSZip.loadAsync(buffer);
    const wordXmlEntries = Object.keys(zip.files).filter(
        (name) => name.startsWith('word/') && name.endsWith('.xml') && !zip.files[name].dir
    );

    const xmlPayloads = await Promise.all(
        wordXmlEntries.map(async (entryName) => ({
            entryName,
            xml: await zip.files[entryName].async('string')
        }))
    );

    const entriesWithMath = xmlPayloads.filter((entry) => entry.xml.includes('oMath'));
    if (entriesWithMath.length === 0) {
        const directResult = await mammoth.convertToHtml({ buffer });
        return directResult.value ?? '';
    }

    const runUuid = crypto.randomUUID();
    const formulaMap = new Map<string, ExtractedFormula>();
    const parser = createQuietXmlParser();
    const serializer = new XMLSerializer();
    let formulaIndex = 0;

    for (const entry of entriesWithMath) {
        const doc = parser.parseFromString(entry.xml, 'text/xml');
        if (!doc.documentElement) {
            continue;
        }

        const targets = collectDocxMathTargets(doc.documentElement);
        if (targets.length === 0) {
            continue;
        }

        for (const target of targets) {
            const parent = target.parentNode;
            if (!parent || !isElementNode(parent)) {
                continue;
            }
            const { placement, mathml } = convertOmmlRootElement(target);
            const token = createPlaceholderToken(runUuid, formulaIndex++);
            formulaMap.set(token, { token, placement, mathml });
            const placeholderNode = createWordPlaceholderNode(doc, parent, token);
            parent.replaceChild(placeholderNode, target);
        }

        zip.file(entry.entryName, serializer.serializeToString(doc));
    }

    if (formulaMap.size === 0) {
        const directResult = await mammoth.convertToHtml({ buffer });
        return directResult.value ?? '';
    }

    const patchedBuffer = await zip.generateAsync({ type: 'nodebuffer' });
    const result = await mammoth.convertToHtml({ buffer: patchedBuffer });
    return replaceFormulaTokens(result.value ?? '', formulaMap);
}

function hasRenderableMathContent(mathml: MathMlString): boolean {
    return !/^<math\b[^>]*>\s*<\/math>$/i.test(mathml);
}

function normalizeOdtObjectPath(rawHref: string): string {
    const cleaned = rawHref.replace(/^\.\//, '').replace(/\/+$/, '');
    return cleaned ? `${cleaned}/content.xml` : '';
}

function findOdtFrameObject(frame: Element): Element | undefined {
    for (const child of getElementChildren(frame)) {
        if ((child.namespaceURI === DRAW_NS || child.nodeName.startsWith('draw:')) && getLocalName(child) === 'object') {
            return child;
        }
    }
    return undefined;
}

function findInlineMathChild(container: Element): Element | undefined {
    for (const child of getElementChildren(container)) {
        if (getLocalName(child).toLowerCase() === 'math') {
            return child;
        }
    }
    return undefined;
}

function resolveOdtPlacement(node: Element, parent: Node | null, mathml: MathMlString): MathPlacement {
    if (getLocalName(node) === 'frame') {
        const anchorType = readAttributeValue(node, TEXT_NS, 'anchor-type', 'text:anchor-type');
        if (anchorType === 'paragraph' || anchorType === 'page' || anchorType === 'frame') {
            return 'block';
        }
        if (anchorType === 'as-char') {
            return 'inline';
        }
    } else if (/^<math\b[^>]*\bdisplay="block"/i.test(mathml)) {
        return 'block';
    }

    if (isElementNode(parent)) {
        const parentName = getLocalName(parent);
        if (parentName !== 'p' && parentName !== 'h' && parentName !== 'span') {
            return 'block';
        }
    }
    return 'inline';
}

function createOdtPlaceholderNode(doc: Document, parent: Node | null, token: PlaceholderToken): Element {
    const parentName = isElementNode(parent) ? getLocalName(parent) : '';
    const isBlockParent = parentName === 'text' || parentName === 'table-cell' || parentName === 'section';
    const el = doc.createElementNS(TEXT_NS, isBlockParent ? 'text:p' : 'text:span');
    el.appendChild(doc.createTextNode(token));
    return el;
}

function collectOdtMathNodes(root: Element): Element[] {
    const targets: Element[] = [];

    const walk = (element: Element): void => {
        const localName = getLocalName(element);
        if (localName === 'frame' && (element.namespaceURI === DRAW_NS || element.nodeName.startsWith('draw:'))) {
            if (findOdtFrameObject(element) || findInlineMathChild(element)) {
                targets.push(element);
                return;
            }
        }
        if (localName.toLowerCase() === 'math') {
            targets.push(element);
            return;
        }
        for (const child of getElementChildren(element)) {
            walk(child);
        }
    };

    walk(root);
    return targets;
}

/**
 * Converts an `.odt` buffer to HTML with sanitized native HTML5 MathML rendering for embedded and inline formulas.
 */
export async function convertOdtBufferToHtml(buffer: Buffer): Promise<string> {
    if (buffer.length === 0) {
        return '';
    }
    const tempInputPath = path.join(os.tmpdir(), `docx-viewer-odt-in-${crypto.randomUUID()}.odt`);
    await fs.writeFile(tempInputPath, buffer);
    try {
        return await convertOdtFileToHtml(tempInputPath);
    } finally {
        await fs.unlink(tempInputPath).catch(() => undefined);
    }
}

/**
 * Converts an `.odt` file to HTML with sanitized native HTML5 MathML rendering for embedded and inline formulas.
 */
export async function convertOdtFileToHtml(filePath: string): Promise<string> {
    const buffer = await fs.readFile(filePath);
    const zip = await JSZip.loadAsync(buffer);
    const contentEntry = zip.file('content.xml');
    if (!contentEntry) {
        return await odt2html.toHTML({ path: filePath });
    }

    const contentXml = await contentEntry.async('string');
    const hasPotentialMath = contentXml.includes('draw:object') || contentXml.includes('math');

    if (!hasPotentialMath) {
        return await odt2html.toHTML({ path: filePath });
    }

    const parser = createQuietXmlParser();
    const serializer = new XMLSerializer();
    const doc = parser.parseFromString(contentXml, 'text/xml');
    if (!doc.documentElement) {
        return await odt2html.toHTML({ path: filePath });
    }

    const candidates = collectOdtMathNodes(doc.documentElement);
    const runUuid = crypto.randomUUID();
    const formulaMap = new Map<string, ExtractedFormula>();
    let formulaIndex = 0;

    for (const candidate of candidates) {
        const parent = candidate.parentNode;
        if (!parent || !isElementNode(parent)) {
            continue;
        }

        let sanitizedMath: MathMlString | undefined;
        const candidateName = getLocalName(candidate);

        if (candidateName === 'frame') {
            const drawObject = findOdtFrameObject(candidate);
            if (drawObject) {
                const href = readAttributeValue(drawObject, XLINK_NS, 'href', 'xlink:href');
                if (href) {
                    const objectPath = normalizeOdtObjectPath(href);
                    const objectEntry = objectPath ? zip.file(objectPath) : null;
                    if (objectEntry) {
                        const objectXml = await objectEntry.async('string');
                        if (objectXml.includes('<math') || objectXml.includes(':math')) {
                            sanitizedMath = sanitizeMathMl(objectXml);
                        }
                    }
                }
                if (!sanitizedMath) {
                    const nestedMath = findInlineMathChild(drawObject);
                    if (nestedMath) {
                        sanitizedMath = sanitizeMathMl(serializer.serializeToString(nestedMath));
                    }
                }
            }

            if (!sanitizedMath) {
                const inlineMath = findInlineMathChild(candidate);
                if (inlineMath) {
                    sanitizedMath = sanitizeMathMl(serializer.serializeToString(inlineMath));
                }
            }
        } else {
            sanitizedMath = sanitizeMathMl(serializer.serializeToString(candidate));
        }

        if (!sanitizedMath || !hasRenderableMathContent(sanitizedMath)) {
            continue;
        }

        const placement = resolveOdtPlacement(candidate, parent, sanitizedMath);
        const token = createPlaceholderToken(runUuid, formulaIndex++);
        formulaMap.set(token, { token, placement, mathml: sanitizedMath });
        const placeholderNode = createOdtPlaceholderNode(doc, parent, token);
        parent.replaceChild(placeholderNode, candidate);
    }

    if (formulaMap.size === 0) {
        return await odt2html.toHTML({ path: filePath });
    }

    zip.file('content.xml', serializer.serializeToString(doc));
    const patchedBuffer = await zip.generateAsync({ type: 'nodebuffer' });
    const tempPath = path.join(os.tmpdir(), `docx-viewer-odt-${crypto.randomUUID()}.odt`);
    await fs.writeFile(tempPath, patchedBuffer);

    try {
        const html = await odt2html.toHTML({ path: tempPath });
        return replaceFormulaTokens(html, formulaMap);
    } finally {
        await fs.unlink(tempPath).catch(() => undefined);
    }
}

import * as assert from 'assert';
import * as fs from 'fs/promises';
import * as os from 'os';
import * as path from 'path';
import JSZip = require('jszip');
import {
    convertDocxBufferToHtml,
    convertOdtBufferToHtml,
    convertOdtFileToHtml,
    convertOmmlToMathMl,
    sanitizeMathMl
} from '../../math_converter';

const OMML_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/math';
const W_NS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';

function wrapOMath(body: string): string {
    return `<m:oMath xmlns:m="${OMML_NS}" xmlns:w="${W_NS}">${body}</m:oMath>`;
}

function wrapOMathPara(body: string): string {
    return `<m:oMathPara xmlns:m="${OMML_NS}" xmlns:w="${W_NS}">${body}</m:oMathPara>`;
}

async function buildDocxBuffer(options: {
    readonly documentBodyXml: string;
    readonly footnotesXml?: string;
}): Promise<Buffer> {
    const zip = new JSZip();

    const contentTypes = [
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
        '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">',
        '  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>',
        '  <Default Extension="xml" ContentType="application/xml"/>',
        '  <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>',
        options.footnotesXml
            ? '  <Override PartName="/word/footnotes.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml"/>'
            : '',
        '</Types>'
    ].join('');

    const rootRels = [
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">',
        '  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>',
        '</Relationships>'
    ].join('');

    const wordRels = [
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">',
        options.footnotesXml
            ? '  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footnotes" Target="footnotes.xml"/>'
            : '',
        '</Relationships>'
    ].join('');

    const documentXml = [
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
        `<w:document xmlns:w="${W_NS}" xmlns:m="${OMML_NS}">`,
        `  <w:body>${options.documentBodyXml}</w:body>`,
        '</w:document>'
    ].join('');

    zip.file('[Content_Types].xml', contentTypes);
    zip.file('_rels/.rels', rootRels);
    zip.file('word/_rels/document.xml.rels', wordRels);
    zip.file('word/document.xml', documentXml);

    if (options.footnotesXml) {
        zip.file('word/footnotes.xml', options.footnotesXml);
    }

    return await zip.generateAsync({ type: 'nodebuffer' });
}

async function buildOdtFile(options: {
    readonly dir: string;
    readonly filename: string;
    readonly contentBodyXml: string;
    readonly extraFiles?: Readonly<Record<string, string | Buffer>>;
}): Promise<string> {
    const zip = new JSZip();
    const manifestEntries = [
        '<manifest:file-entry manifest:full-path="/" manifest:media-type="application/vnd.oasis.opendocument.text"/>',
        '<manifest:file-entry manifest:full-path="content.xml" manifest:media-type="text/xml"/>'
    ];

    if (options.extraFiles) {
        for (const [entryPath, payload] of Object.entries(options.extraFiles)) {
            zip.file(entryPath, payload);
            if (entryPath.endsWith('.xml')) {
                manifestEntries.push(`<manifest:file-entry manifest:full-path="${entryPath}" manifest:media-type="text/xml"/>`);
            }
        }
    }

    const contentXml = [
        '<?xml version="1.0" encoding="UTF-8"?>',
        '<office:document-content',
        ' xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0"',
        ' xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0"',
        ' xmlns:draw="urn:oasis:names:tc:opendocument:xmlns:drawing:1.0"',
        ' xmlns:xlink="http://www.w3.org/1999/xlink"',
        ' xmlns:math="http://www.w3.org/1998/Math/MathML"',
        ' office:version="1.2">',
        ' <office:body><office:text>',
        options.contentBodyXml,
        ' </office:text></office:body>',
        '</office:document-content>'
    ].join('');

    const manifestXml = [
        '<?xml version="1.0" encoding="UTF-8"?>',
        '<manifest:manifest xmlns:manifest="urn:oasis:names:tc:opendocument:xmlns:manifest:1.0" manifest:version="1.2">',
        ...manifestEntries,
        '</manifest:manifest>'
    ].join('');

    zip.file('mimetype', 'application/vnd.oasis.opendocument.text');
    zip.file('content.xml', contentXml);
    zip.file('META-INF/manifest.xml', manifestXml);

    const outPath = path.join(options.dir, options.filename);
    const buf = await zip.generateAsync({ type: 'nodebuffer' });
    await fs.writeFile(outPath, buf);
    return outPath;
}

suite('MathML Converter Test Suite', () => {
    let tempDir: string;

    setup(async () => {
        tempDir = await fs.mkdtemp(path.join(os.tmpdir(), 'docx-viewer-math-'));
    });

    teardown(async () => {
        await fs.rm(tempDir, { recursive: true, force: true });
    });

    test('converts inline oMath vs block oMathPara and stacks multiple oMath rows', () => {
        const inlineResult = convertOmmlToMathMl(wrapOMath('<m:r><m:t>x=1</m:t></m:r>'));
        assert.strictEqual(
            inlineResult,
            '<math xmlns="http://www.w3.org/1998/Math/MathML"><mi>x</mi><mo>=</mo><mn>1</mn></math>'
        );
        assert.ok(!inlineResult.includes('<ms>'));

        const multiBlock = convertOmmlToMathMl(
            wrapOMathPara(
                '<m:oMath><m:r><m:t>a=1</m:t></m:r></m:oMath>'
                + '<m:oMath><m:r><m:t>b=2</m:t></m:r></m:oMath>'
            )
        );
        assert.ok(multiBlock.startsWith('<math xmlns="http://www.w3.org/1998/Math/MathML" display="block">'));
        assert.ok(multiBlock.includes('<mtable><mtr><mtd><mi>a</mi><mo>=</mo><mn>1</mn></mtd></mtr><mtr><mtd><mi>b</mi><mo>=</mo><mn>2</mn></mtd></mtr></mtable>'));
    });

    test('ignores standalone zero-width-space runs and handles nor and sty="p"', () => {
        const ml = convertOmmlToMathMl(
            wrapOMath(
                '<m:r><m:t>&#x200B;</m:t></m:r>'
                + '<m:r><m:rPr><m:sty m:val="p"/></m:rPr><m:t>d</m:t></m:r>'
                + '<m:r><m:t>x</m:t></m:r>'
                + '<m:r><m:rPr><m:nor/></m:rPr><m:t> if </m:t></m:r>'
                + '<m:r><m:rPr><m:nor m:val="off"/></m:rPr><m:t>y</m:t></m:r>'
            )
        );
        assert.ok(!ml.includes('\u200b'));
        assert.ok(ml.includes('<mi mathvariant="normal">d</mi>'));
        assert.ok(ml.includes('<mi>x</mi>'));
        assert.ok(ml.includes('<mtext> if </mtext>'));
        assert.ok(ml.includes('<mi>y</mi>'));
    });

    test('maps Mathematical Alphanumeric Unicode symbols for Chromium MathML Core', () => {
        const ml = convertOmmlToMathMl(
            wrapOMath(
                '<m:r><m:rPr><m:scr m:val="double-struck"/><m:sty m:val="p"/></m:rPr><m:t>IRNZCQHP1</m:t></m:r>'
                + '<m:r><m:rPr><m:scr m:val="script"/><m:sty m:val="p"/></m:rPr><m:t>PBe</m:t></m:r>'
                + '<m:r><m:rPr><m:scr m:val="fraktur"/><m:sty m:val="p"/></m:rPr><m:t>Rg</m:t></m:r>'
                + '<m:r><m:rPr><m:sty m:val="b"/></m:rPr><m:t>A0</m:t></m:r>'
                + '<m:r><m:rPr><m:sty m:val="i"/></m:rPr><m:t>h</m:t></m:r>'
            )
        );
        assert.ok(ml.includes('<mi>𝕀ℝℕℤℂℚℍℙ</mi><mn>𝟙</mn>'), `Expected double-struck symbols in ${ml}`);
        assert.ok(ml.includes('𝒫ℬℯ'), `Expected script symbols in ${ml}`);
        assert.ok(ml.includes('ℜ𝔤'), `Expected fraktur symbols in ${ml}`);
        assert.ok(ml.includes('𝐀'), `Expected bold A in ${ml}`);
        assert.ok(ml.includes('𝟎'), `Expected bold 0 in ${ml}`);
        assert.ok(ml.includes('ℎ'), `Expected Planck h in ${ml}`);
    });

    test('converts subscripts, superscripts, sSubSup, and prescripts (sPre)', () => {
        const ml = convertOmmlToMathMl(
            wrapOMath(
                '<m:sSub><m:e><m:r><m:t>x</m:t></m:r></m:e><m:sub><m:r><m:t>i</m:t></m:r></m:sub></m:sSub>'
                + '<m:sSup><m:e><m:r><m:t>y</m:t></m:r></m:e><m:sup><m:r><m:t>2</m:t></m:r></m:sup></m:sSup>'
                + '<m:sSubSup><m:e><m:r><m:t>z</m:t></m:r></m:e><m:sub><m:r><m:t>0</m:t></m:r></m:sub><m:sup><m:r><m:t>n</m:t></m:r></m:sup></m:sSubSup>'
                + '<m:sPre><m:e><m:r><m:t>C</m:t></m:r></m:e><m:sub><m:r><m:t>n</m:t></m:r></m:sub><m:sup><m:r><m:t>k</m:t></m:r></m:sup></m:sPre>'
            )
        );
        assert.ok(ml.includes('<msub><mi>x</mi><mi>i</mi></msub>'));
        assert.ok(ml.includes('<msup><mi>y</mi><mn>2</mn></msup>'));
        assert.ok(ml.includes('<msubsup><mi>z</mi><mn>0</mn><mi>n</mi></msubsup>'));
        assert.ok(ml.includes('<mmultiscripts><mi>C</mi><mprescripts/><mi>n</mi><mi>k</mi></mmultiscripts>'));
    });

    test('converts fractions (bar, noBar, lin) and radicals (degHide valueless and explicit degree)', () => {
        const ml = convertOmmlToMathMl(
            wrapOMath(
                '<m:f><m:fPr><m:type m:val="bar"/></m:fPr><m:num><m:r><m:t>a</m:t></m:r></m:num><m:den><m:r><m:t>b</m:t></m:r></m:den></m:f>'
                + '<m:f><m:fPr><m:type m:val="noBar"/></m:fPr><m:num><m:r><m:t>n</m:t></m:r></m:num><m:den><m:r><m:t>k</m:t></m:r></m:den></m:f>'
                + '<m:f><m:fPr><m:type m:val="lin"/></m:fPr><m:num><m:r><m:t>p</m:t></m:r></m:num><m:den><m:r><m:t>q</m:t></m:r></m:den></m:f>'
                + '<m:rad><m:radPr><m:degHide/></m:radPr><m:deg><m:r><m:t>2</m:t></m:r></m:deg><m:e><m:r><m:t>x</m:t></m:r></m:e></m:rad>'
                + '<m:rad><m:radPr><m:degHide m:val="0"/></m:radPr><m:deg><m:r><m:t>3</m:t></m:r></m:deg><m:e><m:r><m:t>y</m:t></m:r></m:e></m:rad>'
            )
        );
        assert.ok(ml.includes('<mfrac><mi>a</mi><mi>b</mi></mfrac>'));
        assert.ok(ml.includes('<mfrac linethickness="0"><mi>n</mi><mi>k</mi></mfrac>'));
        assert.ok(ml.includes('<mrow><mi>p</mi><mo>/</mo><mi>q</mi></mrow>'));
        assert.ok(ml.includes('<msqrt><mi>x</mi></msqrt>'));
        assert.ok(ml.includes('<mroot><mi>y</mi><mn>3</mn></mroot>'));
    });

    test('converts n-ary operators (undOvr vs subSup, subHide, supHide)', () => {
        const ml = convertOmmlToMathMl(
            wrapOMath(
                '<m:nary><m:naryPr><m:chr m:val="∑"/><m:limLoc m:val="undOvr"/></m:naryPr>'
                + '<m:sub><m:r><m:t>i=1</m:t></m:r></m:sub><m:sup><m:r><m:t>N</m:t></m:r></m:sup>'
                + '<m:e><m:r><m:t>x</m:t></m:r></m:e></m:nary>'
                + '<m:nary><m:naryPr><m:limLoc m:val="subSup"/><m:subHide/><m:supHide m:val="off"/></m:naryPr>'
                + '<m:sub><m:r><m:t>0</m:t></m:r></m:sub><m:sup><m:r><m:t>T</m:t></m:r></m:sup>'
                + '<m:e><m:r><m:t>f</m:t></m:r></m:e></m:nary>'
            )
        );
        assert.ok(ml.includes('<munderover><mo largeop="true">∑</mo><mrow><mi>i</mi><mo>=</mo><mn>1</mn></mrow><mi>N</mi></munderover>'));
        assert.ok(ml.includes('<msup><mo largeop="true">∫</mo><mi>T</mi></msup>'));
    });

    test('converts delimiters (default, sepChr, empty endChr, noGrow, and non-stretchy plain run parens) without mfenced', () => {
        const ml = convertOmmlToMathMl(
            wrapOMath(
                '<m:r><m:t>G(D)</m:t></m:r>'
                + '<m:d><m:e><m:r><m:t>a</m:t></m:r></m:e><m:e><m:r><m:t>b</m:t></m:r></m:e></m:d>'
                + '<m:d><m:dPr><m:noGrow/></m:dPr><m:e><m:r><m:t>c</m:t></m:r></m:e></m:d>'
                + '<m:d><m:dPr><m:begChr m:val="{"/><m:endChr m:val=""/><m:sepChr m:val=""/></m:dPr>'
                + '<m:e><m:r><m:t>x</m:t></m:r></m:e></m:d>'
            )
        );
        assert.ok(!ml.includes('<mfenced'));
        assert.ok(ml.includes('<mi>G</mi><mo stretchy="false">(</mo><mi>D</mi><mo stretchy="false">)</mo>'));
        assert.ok(ml.includes('<mrow><mo stretchy="true">(</mo><mi>a</mi><mo stretchy="true">|</mo><mi>b</mi><mo stretchy="true">)</mo></mrow>'));
        assert.ok(ml.includes('<mrow><mo stretchy="false">(</mo><mi>c</mi><mo stretchy="false">)</mo></mrow>'));
        assert.ok(ml.includes('<mrow><mo stretchy="true">{</mo><mi>x</mi></mrow>'));
    });

    test('converts func, limLow, limUpp, acc, bar, groupChr, borderBox, box, phant, m, and eqArr', () => {
        const ml = convertOmmlToMathMl(
            wrapOMath(
                '<m:func><m:fName><m:r><m:t>s</m:t></m:r><m:r><m:t>i</m:t></m:r><m:r><m:t>n</m:t></m:r></m:fName><m:e><m:r><m:t>x</m:t></m:r></m:e></m:func>'
                + '<m:limLow><m:e><m:r><m:t>lim</m:t></m:r></m:e><m:lim><m:r><m:t>n</m:t></m:r></m:lim></m:limLow>'
                + '<m:limUpp><m:e><m:r><m:t>x</m:t></m:r></m:e><m:lim><m:r><m:t>0</m:t></m:r></m:lim></m:limUpp>'
                + '<m:acc><m:accPr><m:chr m:val="\u0302"/></m:accPr><m:e><m:r><m:t>σ</m:t></m:r></m:e></m:acc>'
                + '<m:bar><m:barPr><m:pos m:val="bot"/></m:barPr><m:e><m:r><m:t>u</m:t></m:r></m:e></m:bar>'
                + '<m:groupChr><m:groupChrPr><m:chr m:val="︷"/><m:pos m:val="top"/></m:groupChrPr><m:e><m:r><m:t>ab</m:t></m:r></m:e></m:groupChr>'
                + '<m:borderBox><m:e><m:r><m:t>B</m:t></m:r></m:e></m:borderBox>'
                + '<m:box><m:e><m:r><m:t>X</m:t></m:r></m:e></m:box>'
                + '<m:phant><m:e><m:r><m:t>P</m:t></m:r></m:e></m:phant>'
                + '<m:m><m:mr><m:e><m:r><m:t>1</m:t></m:r></m:e><m:e><m:r><m:t>2</m:t></m:r></m:e></m:mr></m:m>'
                + '<m:eqArr><m:e><m:r><m:t>a &amp;= 1</m:t></m:r></m:e><m:e><m:r><m:t>b &amp;= 2</m:t></m:r></m:e></m:eqArr>'
            )
        );
        assert.ok(ml.includes('<mrow><mi>sin</mi><mo>&#x2061;</mo><mi>x</mi></mrow>'));
        assert.ok(ml.includes('<munder><mi>lim</mi><mi>n</mi></munder>'));
        assert.ok(ml.includes('<mover><mi>x</mi><mn>0</mn></mover>'));
        assert.ok(ml.includes('<mover accent="true"><mi>σ</mi><mo>\u02c6</mo></mover>'));
        assert.ok(ml.includes('<munder><mi>u</mi><mo>_</mo></munder>'));
        assert.ok(ml.includes('<mover><mi>ab</mi><mo stretchy="true">︷</mo></mover>'));
        assert.ok(ml.includes('<mrow style="border: 1px solid currentColor; padding: 0.12em 0.25em;"><mi>B</mi></mrow>'));
        assert.ok(ml.includes('<mphantom><mi>P</mi></mphantom>'));
        assert.ok(ml.includes('<mtable><mtr><mtd><mn>1</mn></mtd><mtd><mn>2</mn></mtd></mtr></mtable>'));
        assert.ok(ml.includes('<mtable><mtr><mtd><mi>a</mi></mtd><mtd><mo>=</mo><mn>1</mn></mtd></mtr><mtr><mtd><mi>b</mi></mtd><mtd><mo>=</mo><mn>2</mn></mtd></mtr></mtable>'));
        assert.ok(!ml.includes('&amp;'));
    });

    test('converts DOCX buffers with inline, block, footnotes, $ signs, and escaping', async () => {
        const plainDocx = await buildDocxBuffer({
            documentBodyXml: '<w:p><w:r><w:t>No math here</w:t></w:r></w:p>'
        });
        const plainHtml = await convertDocxBufferToHtml(plainDocx);
        assert.strictEqual(plainHtml, '<p>No math here</p>');

        const mathDocx = await buildDocxBuffer({
            documentBodyXml: [
                '<w:p><w:r><w:t>Inline </w:t></w:r>',
                '<m:oMath><m:r><m:t>x+$$&amp;$1</m:t></m:r></m:oMath>',
                '<w:r><w:t> literal DOCX_MATH_fake_0_END</w:t></w:r></w:p>',
                '<w:p><m:oMathPara><m:oMath><m:f><m:num><m:r><m:t>&lt;script&gt;</m:t></m:r></m:num><m:den><m:r><m:t>2</m:t></m:r></m:den></m:f></m:oMath></m:oMathPara></w:p>',
                '<w:sdt><w:sdtContent><m:oMathPara><m:oMath><m:r><m:t>s=9</m:t></m:r></m:oMath></m:oMathPara></w:sdtContent></w:sdt>',
                '<w:p><w:r><w:t>See footnote</w:t></w:r><w:r><w:footnoteReference w:id="1"/></w:r></w:p>'
            ].join(''),
            footnotesXml: [
                '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
                `<w:footnotes xmlns:w="${W_NS}" xmlns:m="${OMML_NS}">`,
                '<w:footnote w:id="1"><w:p><w:r><w:t>Note </w:t></w:r>',
                '<m:oMath><m:sSup><m:e><m:r><m:t>e</m:t></m:r></m:e><m:sup><m:r><m:t>x</m:t></m:r></m:sup></m:sSup></m:oMath>',
                '</w:p></w:footnote></w:footnotes>'
            ].join('')
        });

        const html = await convertDocxBufferToHtml(mathDocx);
        assert.ok(html.includes('<math xmlns="http://www.w3.org/1998/Math/MathML"><mi>x</mi><mo>+</mo><mi>$$</mi><mo>&amp;</mo><mi>$</mi><mn>1</mn></math>'));
        assert.ok(html.includes('DOCX_MATH_fake_0_END'));
        assert.ok(html.includes('<p><math xmlns="http://www.w3.org/1998/Math/MathML" display="block"><mfrac>'));
        assert.ok(!html.includes('<script>'));
        assert.ok(html.includes('<mo>&lt;</mo><mi>script</mi><mo>&gt;</mo>'));
        assert.ok(html.includes('<math xmlns="http://www.w3.org/1998/Math/MathML" display="block"><mi>s</mi><mo>=</mo><mn>9</mn></math>'));
        assert.ok(html.includes('<msup><mi>e</mi><mi>x</mi></msup>'));
    });

    test('sanitizes ODT MathML by dropping semantics annotations and XSS payloads', () => {
        const sanitized = sanitizeMathMl(
            '<math:math xmlns:math="http://www.w3.org/1998/Math/MathML" display="block" onload="alert(1)">'
            + '<math:semantics>'
            + '<math:mrow><math:mfrac><math:mi href="javascript:evil()">x</math:mi><math:mi>y</math:mi></math:mfrac></math:mrow>'
            + '<math:annotation encoding="StarMath 5.0">x over y</math:annotation>'
            + '<math:annotation-xml encoding="MathML-Content"><script>alert(2)</script></math:annotation-xml>'
            + '</math:semantics>'
            + '<script>alert(3)</script>'
            + '<img src="x" onerror="alert(4)"/>'
            + '<iframe src="https://evil.example"/>'
            + '<foreignObject><div>bad</div></foreignObject>'
            + '</math:math>'
        );

        assert.strictEqual(
            sanitized,
            '<math xmlns="http://www.w3.org/1998/Math/MathML" display="block"><mrow><mfrac><mi>x</mi><mi>y</mi></mfrac></mrow></math>'
        );
        assert.ok(!sanitized.includes('StarMath'));
        assert.ok(!sanitized.includes('x over y'));
        assert.ok(!sanitized.includes('script'));
        assert.ok(!sanitized.includes('alert'));
        assert.ok(!sanitized.includes('href'));
        assert.ok(!sanitized.includes('onload'));
    });

    test('converts ODT files with external Object N/content.xml and inline math:math without broken replacement images', async () => {
        const odtPath = await buildOdtFile({
            dir: tempDir,
            filename: 'equations.odt',
            contentBodyXml: [
                '<text:p>Inline: <draw:frame text:anchor-type="as-char"><draw:object xlink:href="./Object 1"/><draw:image xlink:href="ObjectReplacements/Object 1"/></draw:frame></text:p>',
                '<text:p>Bare: <math:math><math:mi>z</math:mi><math:mo>=</math:mo><math:mn>3</math:mn></math:math></text:p>',
                '<draw:frame text:anchor-type="paragraph"><draw:object xlink:href="./Object 2"/><draw:image xlink:href="ObjectReplacements/Object 2"/></draw:frame>'
            ].join(''),
            extraFiles: {
                'Object 1/content.xml': [
                    '<?xml version="1.0" encoding="UTF-8"?>',
                    '<math xmlns="http://www.w3.org/1998/Math/MathML">',
                    '<semantics><mrow><mi>a</mi><mo>+</mo><mi>b</mi></mrow><annotation encoding="StarMath 5.0">a + b</annotation></semantics>',
                    '</math>'
                ].join(''),
                'ObjectReplacements/Object 1': Buffer.from('FAKE_SVM_BINARY'),
                'Object 2/content.xml': [
                    '<?xml version="1.0" encoding="UTF-8"?>',
                    '<math xmlns="http://www.w3.org/1998/Math/MathML">',
                    '<mfrac><mi>u</mi><mi>v</mi></mfrac><script>evil()</script>',
                    '</math>'
                ].join(''),
                'ObjectReplacements/Object 2': Buffer.from('FAKE_SVM_BINARY_2')
            }
        });

        const html = await convertOdtFileToHtml(odtPath);
        assert.ok(html.includes('<math xmlns="http://www.w3.org/1998/Math/MathML"><mrow><mi>a</mi><mo>+</mo><mi>b</mi></mrow></math>'));
        assert.ok(html.includes('<math xmlns="http://www.w3.org/1998/Math/MathML"><mi>z</mi><mo>=</mo><mn>3</mn></math>'));
        assert.ok(html.includes('<math display="block" xmlns="http://www.w3.org/1998/Math/MathML"><mfrac><mi>u</mi><mi>v</mi></mfrac></math>'));
        assert.ok(!html.includes('data:image;base64'));
        assert.ok(!html.includes('StarMath'));
        assert.ok(!html.includes('<script>'));

        const odtBuf = await fs.readFile(odtPath);
        const bufHtml = await convertOdtBufferToHtml(odtBuf);
        assert.strictEqual(bufHtml, html);
        assert.strictEqual(await convertOdtBufferToHtml(Buffer.alloc(0)), '');

        const nonMathFrameOdt = await buildOdtFile({
            dir: tempDir,
            filename: 'chart_frame.odt',
            contentBodyXml: '<text:p><draw:frame text:anchor-type="as-char"><draw:object xlink:href="./Object 9"/><draw:image xlink:href="Pictures/chart.png"/></draw:frame></text:p>',
            extraFiles: {
                'Object 9/content.xml': '<?xml version="1.0" encoding="UTF-8"?><office:document-content><!-- <math -->not math</office:document-content>',
                'Pictures/chart.png': Buffer.from('PNG_PLACEHOLDER')
            }
        });
        const chartHtml = await convertOdtFileToHtml(nonMathFrameOdt);
        assert.ok(chartHtml.includes('data:image;base64,'), 'Non-math ODT draw:frame fallback image must remain intact');
        assert.ok(!chartHtml.includes('<math'), 'Malformed or non-math ODT object must not emit empty <math>');
    });
});

"use strict";
Object.defineProperty(exports, "__esModule", { value: true });
exports.captureTextBases = captureTextBases;
exports.applyTextBases = applyTextBases;
exports.collectTableStyles = collectTableStyles;
exports.ensureTableStyles = ensureTableStyles;
// 別のファイルへの貼り付けで、要素が継承していた文字の書式と、表のスタイルを持ち込む（ADR-0035、設計書 7 章「要素の操作」）。
// テーマの色とフォント（a:schemeClr、+mn-lt など）は参照のまま書くので、貼り付け先のテーマで解決される。
const own_1 = require("../shared/own.js");
const inherit_1 = require("./inherit.js");
const parse_1 = require("./parse.js");
const package_1 = require("./package.js");
const tableStyle_1 = require("./tableStyle.js");
const xml_1 = require("./xml.js");
const FILLS = ['a:noFill', 'a:solidFill', 'a:gradFill', 'a:blipFill', 'a:pattFill', 'a:grpFill'];
const LEVELS = [1, 2, 3, 4, 5, 6, 7, 8, 9];
/** el が names のどれかか（名前空間で比べる。接頭辞が a: でないファイルもあるため）。 */
function isOneOf(el, names) {
    for (const n of names)
        if ((0, xml_1.is)(el, n))
            return true;
    return false;
}
/**
 * entries（優先する順）を 1 つの要素にまとめる。属性は先に見つかった値、子要素は並びの表の組ごとに先に見つかったもの
 * （a:defRPr だけは中身をさらにまとめる）。読み込み（parse.ts の lookupP・lookupR）と同じ優先順位にする。何もなければ undefined。
 */
function mergeEls(doc, qname, entries) {
    const out = (0, xml_1.create)(doc, qname);
    for (const { el, skip } of entries) {
        for (let i = 0; i < el.attributes.length; i++) {
            const a = el.attributes.item(i);
            if (a.name === 'xmlns' || a.name.startsWith('xmlns:'))
                continue;
            if (qname === 'a:defRPr' && skip?.has(`@${a.name}`))
                continue;
            if (a.namespaceURI ? out.hasAttributeNS(a.namespaceURI, a.localName) : out.hasAttribute(a.name))
                continue;
            if (a.namespaceURI)
                out.setAttributeNS(a.namespaceURI, a.name, a.value);
            else
                out.setAttribute(a.name, a.value);
        }
    }
    for (const group of (0, xml_1.childOrder)(qname) ?? []) {
        if (group.includes('a:extLst'))
            continue;
        const usable = (e) => (0, xml_1.kids)(e.el).filter((k) => isOneOf(k, group) && !(qname === 'a:defRPr' && e.skip && isOneOf(k, e.skip)));
        if (group.length === 1 && group[0] === 'a:defRPr') {
            const sub = entries.flatMap((e) => usable(e).map((k) => ({ el: k, skip: e.skip })));
            const merged = sub.length ? mergeEls(doc, 'a:defRPr', sub) : undefined;
            if (merged)
                out.appendChild(merged);
            continue;
        }
        for (const e of entries) {
            const found = usable(e)[0];
            if (!found)
                continue;
            out.appendChild(doc.importNode(found, true));
            break;
        }
    }
    return out.attributes.length || out.firstChild ? out : undefined;
}
function scratchDoc() {
    return (0, xml_1.parseXml)(`<w xmlns:a="${xml_1.NS.a}"/>`);
}
/** 図形・表のセルが継承している書式（自身の a:lstStyle・a:bodyPr を除く）。 */
function baseOf(chain, tx, withBody) {
    const ownLst = (0, xml_1.kid)(tx, 'a:lstStyle');
    const ownBody = (0, xml_1.kid)(tx, 'a:bodyPr');
    const items = chain.items.filter((it) => !(it.kind === 'lst' && it.el === ownLst));
    const fontRefAt = items.findIndex((it) => it.kind === 'fontRef');
    const fontRef = fontRefAt >= 0 ? items[fontRefAt] : undefined;
    const skip = new Set();
    if (fontRef?.kind === 'fontRef') {
        if (fontRef.latin)
            skip.add('a:latin');
        if (fontRef.ea)
            skip.add('a:ea');
        if (fontRef.color)
            for (const f of FILLS)
                skip.add(f);
        if (fontRef.bold !== undefined)
            skip.add('@b');
        if (fontRef.italic !== undefined)
            skip.add('@i');
    }
    const doc = scratchDoc();
    const lst = (0, xml_1.create)(doc, 'a:lstStyle');
    for (const n of LEVELS) {
        const entries = [];
        items.forEach((it, i) => {
            if (it.kind !== 'lst')
                return;
            const s = fontRefAt >= 0 && i > fontRefAt ? skip : undefined;
            const lvl = (0, xml_1.kid)(it.el, `a:lvl${n}pPr`);
            if (lvl)
                entries.push({ el: lvl, skip: s });
            const def = (0, xml_1.kid)(it.el, 'a:defPPr');
            if (def)
                entries.push({ el: def, skip: s });
        });
        const merged = mergeEls(doc, `a:lvl${n}pPr`, entries);
        if (merged)
            lst.appendChild(merged);
    }
    const base = { lstStyle: (0, xml_1.serializeXml)(lst) };
    if (withBody) {
        const body = mergeEls(doc, 'a:bodyPr', chain.bodyPrs.filter((b) => b !== ownBody).map((el) => ({ el })));
        if (body)
            base.bodyPr = (0, xml_1.serializeXml)(body);
    }
    return base;
}
/**
 * テキスト（p:txBody か、表のセルの a:txBody）が継承している書式。図形はプレースホルダーなら a:bodyPr も含める。
 * 継承元が分からなければ undefined。
 */
function inheritedBase(ctx, tx) {
    const owner = tx.parentNode;
    if (!owner)
        return undefined;
    if ((0, xml_1.is)(tx, 'p:txBody'))
        return baseOf((0, inherit_1.textChain)(ctx, owner, (0, inherit_1.phSources)(ctx, owner, 'slide'), 'slide'), tx, !!(0, inherit_1.phOf)(owner));
    // 表のセル：a:tc → a:tr → a:tbl
    const tr = owner.parentNode;
    const tbl = tr?.parentNode;
    if (!(0, xml_1.is)(owner, 'a:tc') || !tr || !(0, xml_1.is)(tr, 'a:tr') || !tbl || !(0, xml_1.is)(tbl, 'a:tbl'))
        return undefined;
    const row = (0, xml_1.kidsNamed)(tbl, 'a:tr').indexOf(tr);
    const col = (0, xml_1.kidsNamed)(tr, 'a:tc').indexOf(owner);
    return baseOf((0, parse_1.tableCellChain)(ctx, tbl, row, col), tx, false);
}
/** el の中のテキスト（図形の p:txBody と表のセルの a:txBody。文書順）。 */
function textBodies(el) {
    return (0, xml_1.descendants)(el).filter((d) => (0, xml_1.is)(d, 'p:txBody') || (0, xml_1.is)(d, 'a:txBody'));
}
function ctxOf(txn, slidePath) {
    return (0, inherit_1.buildSlideCtx)(txn, slidePath, (0, inherit_1.readPresentation)(txn).defaultTextStyle);
}
/**
 * el の中のテキスト（図形と表のセル。文書順）ごとに、継承していた書式を集める。placeholders が false なら、
 * プレースホルダーは null（スライドの貼り付けでは、プレースホルダーは貼り付け先のレイアウトに従う）。
 */
function captureTextBases(txn, slidePath, el, placeholders) {
    const ctx = ctxOf(txn, slidePath);
    return textBodies(el).map((tx) => {
        const owner = tx.parentNode;
        if (!owner || (!placeholders && (0, xml_1.is)(tx, 'p:txBody') && (0, inherit_1.phOf)(owner)))
            return null;
        return inheritedBase(ctx, tx) ?? null;
    });
}
function parseBaseEl(doc, xml, qname) {
    if (typeof xml !== 'string' || !xml)
        return undefined;
    try {
        const el = (0, xml_1.fragment)(doc, xml);
        return (0, xml_1.is)(el, qname) ? el : undefined;
    }
    catch {
        return undefined;
    }
}
/** 図形 1 つに、コピー元の継承していた書式を書く。貼り付け先で継承する書式と同じなら何もしない。 */
function applyBase(ctx, tx, base) {
    const here = inheritedBase(ctx, tx);
    const doc = tx.ownerDocument;
    if (here?.lstStyle !== base.lstStyle) {
        const src = parseBaseEl(doc, base.lstStyle, 'a:lstStyle');
        if (src) {
            const ownLst = (0, xml_1.kid)(tx, 'a:lstStyle');
            const lst = (0, xml_1.create)(doc, 'a:lstStyle');
            for (const n of LEVELS) {
                const name = `a:lvl${n}pPr`;
                const entries = [(0, xml_1.kid)(ownLst, name), (0, xml_1.kid)(ownLst, 'a:defPPr'), (0, xml_1.kid)(src, name)].flatMap((el) => (el ? [{ el }] : []));
                const merged = mergeEls(doc, name, entries);
                if (merged)
                    lst.appendChild(merged);
            }
            const ext = (0, xml_1.kid)(ownLst, 'a:extLst');
            if (ext)
                lst.appendChild(ext.cloneNode(true));
            (0, xml_1.remove)(ownLst);
            (0, xml_1.insertChildInOrder)(tx, lst);
        }
    }
    if (base.bodyPr !== undefined && here?.bodyPr !== base.bodyPr) {
        const src = parseBaseEl(doc, base.bodyPr, 'a:bodyPr');
        const ownBody = (0, xml_1.kid)(tx, 'a:bodyPr');
        if (src) {
            const merged = mergeEls(doc, 'a:bodyPr', [ownBody, src].flatMap((el) => (el ? [{ el }] : [])));
            const ext = (0, xml_1.kid)(ownBody, 'a:extLst');
            if (merged && ext)
                merged.appendChild(ext.cloneNode(true));
            (0, xml_1.remove)(ownBody);
            if (merged)
                (0, xml_1.insertChildInOrder)(tx, merged);
        }
    }
}
/**
 * 貼り付けた el（スライドの spTree に置いたあと）の図形に、captureTextBases で集めた書式を書く。
 * 図形の数がコピーしたときと違えば、何もしない（取り違えて別の図形に書かないように）。
 */
function applyTextBases(txn, slidePath, el, bases) {
    if (!Array.isArray(bases))
        return;
    const bodies = textBodies(el);
    if (bodies.length !== bases.length)
        return;
    const ctx = ctxOf(txn, slidePath);
    bodies.forEach((tx, i) => {
        const b = bases[i];
        if (!b || typeof b !== 'object' || typeof b.lstStyle !== 'string')
            return;
        applyBase(ctx, tx, b);
    });
}
/** el の中の表が参照する表スタイルのうち、このファイルの tableStyles.xml にだけ定義があるもの（styleId → a:tblStyle の XML）。 */
function collectTableStyles(txn, el, out) {
    for (const tblPr of (0, xml_1.descendants)(el, 'a:tblPr')) {
        const id = (0, xml_1.kid)(tblPr, 'a:tableStyleId')?.textContent?.trim();
        if (!id || Object.hasOwn(out, id))
            continue;
        const xml = (0, tableStyle_1.customTableStyleXml)(txn, id);
        if (xml)
            out[id] = xml;
    }
}
/**
 * 貼り付け先に定義がない表スタイル（組み込みでもない）を、貼り付け先の tableStyles.xml に足す。
 * tableStyles.xml がなければ足さない（表は表スタイルなしで表示される）。
 */
function ensureTableStyles(txn, styles) {
    if (!styles || typeof styles !== 'object')
        return;
    const rec = styles;
    const p = (0, tableStyle_1.tableStylesPath)(txn);
    if (!p)
        return;
    for (const id of Object.keys(rec)) {
        const xml = (0, own_1.own)(rec, id);
        if (typeof xml !== 'string' || (0, tableStyle_1.hasTableStyle)(txn, id))
            continue;
        const doc = txn.edit(p);
        const lst = (0, package_1.rootEl)(doc);
        if (!(0, xml_1.is)(lst, 'a:tblStyleLst'))
            return;
        const el = parseBaseEl(doc, xml, 'a:tblStyle');
        if (!el || (0, xml_1.attr)(el, 'styleId')?.toUpperCase() !== id.toUpperCase())
            continue;
        lst.appendChild(el);
    }
}

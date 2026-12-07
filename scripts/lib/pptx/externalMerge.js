"use strict";
Object.defineProperty(exports, "__esModule", { value: true });
exports.DEFAULT_MERGE_LIMITS = exports.ExternalMergeUnsupported = void 0;
exports.mergeContent = mergeContent;
exports.summarizeContentMerge = summarizeContentMerge;
const comments_1 = require("./comments.js");
const contentHash_1 = require("./contentHash.js");
const stripComments_1 = require("./stripComments.js");
const creationIds_1 = require("./creationIds.js");
const edit_1 = require("./edit.js");
const elements_1 = require("./elements.js");
const inherit_1 = require("./inherit.js");
const package_1 = require("./package.js");
const parse_1 = require("./parse.js");
const slideClipboard_1 = require("./slideClipboard.js");
const slides_1 = require("./slides.js");
const types_1 = require("./types.js");
const xml_1 = require("./xml.js");
/** このマージでは取り込めない（呼び出し側は従来の確認に戻す）。メッセージは利用者向けの日本語。 */
class ExternalMergeUnsupported extends Error {
    constructor(message) {
        super(message);
        this.name = 'ExternalMergeUnsupported';
    }
}
exports.ExternalMergeUnsupported = ExternalMergeUnsupported;
const SECTION_EXT_URI = '{521415D9-36F7-43E2-AB2F-B90AF26B5E84}';
/** コメントのために付けた拡張（比べるときに除き、ディスクのスライドの枠を採るときはエディタの値を残す）。 */
const COMMENT_EXT_URIS = new Set([creationIds_1.URI_COMMENT_REL, creationIds_1.URI_SLIDE_CREATION_ID, creationIds_1.URI_SHAPE_CREATION_ID]);
/** 両方で変えていればエディタの側を残すパーツ（保存日時や表示の状態で、利用者が選ぶ意味がない）。 */
const METADATA_PATH = /^(docProps\/|ppt\/viewProps\.xml$|ppt\/_rels\/viewProps\.xml\.rels$)/i;
const SLIDE_LIKE_PATH = /^ppt\/(slides|notesSlides)\//i;
exports.DEFAULT_MERGE_LIMITS = { elementsPerSlide: 5_000, slides: 2_000 };
function choiceOf(ctx, id) {
    const c = ctx.choices && Object.hasOwn(ctx.choices, id) ? ctx.choices[id] : undefined;
    return c === 'disk' ? 'disk' : 'local';
}
// ---------------------------------------------------------------------------
// 比べる形
// ---------------------------------------------------------------------------
/** XML のパーツを比べる形（根の要素を書き直した文字列。python-pptx は XML 宣言の書き方を変えるので、バイト列では比べない）。 */
function canonPart(r, p) {
    if (!r.has(p))
        return undefined;
    if (!(0, package_1.isXmlPath)(p))
        return r.bytes(p);
    if (p.endsWith('.rels')) {
        return (0, package_1.readRels)(r, (0, package_1.sourceOfRels)(p))
            .map((x) => `${x.id}|${x.type}|${x.external ? 'ext:' : ''}${x.target}`)
            .sort()
            .join('\n');
    }
    try {
        return (0, xml_1.serializeXml)((0, package_1.rootEl)(r.dom(p)));
    }
    catch {
        return r.text(p);
    }
}
function samePart(a, b, p) {
    const x = canonPart(a, p);
    const y = canonPart(b, p);
    if (x === undefined || y === undefined)
        return x === y;
    if (typeof x === 'string' || typeof y === 'string')
        return x === y;
    return (0, package_1.sameData)(x, y);
}
/** パス → p:sldId@id。 */
function slideIdsByPath(r) {
    return new Map((0, inherit_1.readPresentation)(r).slides.map((s) => [s.path, s.id]));
}
/** 関係の ID → 比べる形（種類と参照先。スライドへのリンクは p:sldId@id で表す。パーツ名は付け直されうるため）。 */
function relIndex(r, part, ids) {
    const out = new Map();
    for (const x of (0, package_1.readRels)(r, part)) {
        const target = x.external ? `ext:${x.target}` : x.type === package_1.REL.slide ? `slide:${ids.get(x.target) ?? x.target}` : x.target;
        out.set(x.id, `${x.type}|${target}`);
    }
    return out;
}
/** 要素を比べる形。関係の ID を参照先に置き換え、図形の作成 ID（コメントのアンカー用）を除く。 */
function canonNode(el, rels) {
    const c = el.cloneNode(true);
    (0, creationIds_1.dropShapeCreationIds)(c);
    for (const a of (0, edit_1.rAttrs)(c))
        a.owner.setAttributeNS(xml_1.NS.r, a.name, rels.get(a.value) ?? `?${a.value}`);
    return (0, xml_1.serializeXml)(c);
}
/** コメントのために付けた拡張（p188:commentRel、スライドの作成 ID）を取り除く。空になった extLst も。 */
function dropCommentExts(root) {
    for (const ext of [root, ...(0, xml_1.descendants)(root)].filter((e) => e.localName === 'ext' && COMMENT_EXT_URIS.has((0, xml_1.attr)(e, 'uri') ?? ''))) {
        const lst = ext.parentNode;
        (0, xml_1.remove)(ext);
        if (lst && lst.localName === 'extLst' && (0, xml_1.kids)(lst).length === 0)
            (0, xml_1.remove)(lst);
    }
}
function shapeKids(tree) {
    return (0, xml_1.kids)(tree).filter((k) => (0, xml_1.isAny)(k, inherit_1.SHAPE_KINDS));
}
function keyedShapes(tree) {
    const counts = new Map();
    return shapeKids(tree).map((el) => {
        const id = (0, xml_1.attr)((0, inherit_1.cNvPrOf)(el), 'id') ?? '?';
        const n = (counts.get(id) ?? 0) + 1;
        counts.set(id, n);
        return { key: n === 1 ? id : `${id}#${n}`, el };
    });
}
function slideData(ctx, r, s, ids) {
    const root = (0, package_1.rootEl)(r.dom(s.path));
    if (shapeKids((0, elements_1.spTreeOf)(root)).length > ctx.limits.elementsPerSlide)
        throw new ExternalMergeUnsupported('図形の多すぎるスライドがあるため、マージできません');
    const rels = relIndex(r, s.path, ids);
    const els = keyedShapes((0, elements_1.spTreeOf)(root)).map(({ key, el }) => ({ key, el, canon: canonNode(el, rels) }));
    const shellRoot = root.cloneNode(true);
    for (const k of shapeKids((0, elements_1.spTreeOf)(shellRoot)))
        (0, xml_1.remove)(k);
    dropCommentExts(shellRoot);
    for (const a of (0, edit_1.rAttrs)(shellRoot))
        a.owner.setAttributeNS(xml_1.NS.r, a.name, rels.get(a.value) ?? `?${a.value}`);
    const shell = `${(0, xml_1.serializeXml)(shellRoot)}\nlayout:${(0, inherit_1.layoutPathOf)(r, s.path) ?? ''}`;
    const cpart = (0, comments_1.threadElsOf)(r, s.path)?.part;
    return { id: s.id, path: s.path, els, shell, notes: (0, parse_1.readNotes)(r, s.path), comments: cpart ? canonPart(r, cpart) ?? '' : '' };
}
function sameSlide(a, b) {
    if (a.shell !== b.shell || a.notes !== b.notes || a.comments !== b.comments || a.els.length !== b.els.length)
        return false;
    return a.els.every((e, i) => e.key === b.els[i].key && e.canon === b.els[i].canon);
}
const sameList = (a, b) => a.length === b.length && a.every((x, i) => x === b[i]);
/** 3 者の値から採る側。両方が違うように変えていれば conflict。 */
function pick3(b, l, d) {
    if (l === b)
        return d === b ? 'L' : 'D';
    if (d === b || l === d)
        return 'L';
    return 'conflict';
}
/**
 * 並びの 3 者マージ。共通のもの（common）の順を片方だけが変えていれば、その側の並びを基にし、もう片方にだけあるものを
 * その側で直前にあったものの後ろに入れる。両方が違うように変えていれば conflict（choice の側を基にする）。
 */
function mergeOrder(b, l, d) {
    const inL = new Set(l);
    const inD = new Set(d);
    const common = new Set(b.filter((x) => inL.has(x) && inD.has(x)));
    const oB = b.filter((x) => common.has(x));
    const oL = l.filter((x) => common.has(x));
    const oD = d.filter((x) => common.has(x));
    let primary = 'L';
    let conflict = false;
    if (sameList(oL, oB))
        primary = sameList(oD, oB) ? 'L' : 'D';
    else if (!sameList(oD, oB) && !sameList(oL, oD))
        conflict = true;
    return { conflict, primary };
}
function buildOrder(primaryList, otherList, present) {
    const out = primaryList.filter((x) => present.has(x));
    const seen = new Set(out);
    const inOther = new Set(otherList);
    otherList.forEach((x, i) => {
        if (!present.has(x) || seen.has(x))
            return;
        let at = 0;
        for (let j = i - 1; j >= 0; j--) {
            const k = out.indexOf(otherList[j]);
            if (k >= 0) {
                at = k + 1;
                break;
            }
        }
        // 同じ位置に両方が足したものは、基にした側（primary）のものを先に置く
        while (at < out.length && !inOther.has(out[at]))
            at++;
        out.splice(at, 0, x);
        seen.add(x);
    });
    // どちらの並びにもないもの（ないはず）は最後に
    for (const x of present)
        if (!seen.has(x))
            out.push(x);
    return out;
}
// ---------------------------------------------------------------------------
// 関係の付け替え
// ---------------------------------------------------------------------------
function slideIdAt(r, path) {
    return (0, inherit_1.readPresentation)(r).slides.find((s) => s.path === path)?.id;
}
function sameRelTarget(ctx, l, d) {
    if (l.type !== d.type || l.external !== d.external)
        return false;
    if (l.external)
        return l.target === d.target;
    if (d.type === package_1.REL.slide) {
        const did = slideIdAt(ctx.disk, d.target);
        return did !== undefined && (ctx.slideIdMap.get(did) ?? did) === slideIdAt(ctx.txn, l.target);
    }
    const lb = ctx.txn.bytes(l.target);
    const db = ctx.disk.bytes(d.target);
    return !!lb && !!db && (0, package_1.sameData)(lb, db);
}
/** ディスクのスライドの関係 rel を、エディタのスライド lPath の関係にする（作るか、同じものを使う）。null なら参照を外す。 */
function mapRel(ctx, lPath, rel) {
    if (!rel)
        return null;
    const lRels = (0, package_1.readRels)(ctx.txn, lPath);
    const same = lRels.find((x) => x.id === rel.id && sameRelTarget(ctx, x, rel)) ?? lRels.find((x) => sameRelTarget(ctx, x, rel));
    if (same)
        return same.id;
    if (rel.external)
        return (0, edit_1.isSafeExternalRel)(rel) ? ctx.txn.addRel(lPath, rel.type, rel.target, true) : null;
    if (edit_1.COPY_PART_TYPES.includes(rel.type)) {
        const p = ctx.resolvePart(rel.target, rel.type);
        return p ? ctx.txn.addRel(lPath, rel.type, p) : null;
    }
    if (rel.type === package_1.REL.slide) {
        const did = slideIdAt(ctx.disk, rel.target);
        const lid = did === undefined ? undefined : (ctx.slideIdMap.get(did) ?? did);
        const lp = lid === undefined ? undefined : (0, inherit_1.readPresentation)(ctx.txn).slides.find((s) => s.id === lid)?.path;
        return lp ? ctx.txn.addRel(lPath, package_1.REL.slide, lp) : null;
    }
    if (rel.type === package_1.REL.slideLayout || rel.type === package_1.REL.notesSlide || (0, slides_1.isCommentRel)(rel.type))
        return null;
    throw new ExternalMergeUnsupported(`ディスク上の変更に、取り込めない種類の部品（${rel.type.split('/').pop() ?? rel.type}）があります`);
}
/** ディスクのスライド dPath の要素を、エディタのスライド lPath に置くときの r:* の付け替え。 */
function relMapper(ctx, lPath, dPath) {
    const dRels = (0, package_1.readRels)(ctx.disk, dPath);
    const cache = new Map();
    return (node) => {
        for (const a of (0, edit_1.rAttrs)(node)) {
            let nid = cache.get(a.value);
            if (nid === undefined) {
                nid = mapRel(ctx, lPath, dRels.find((x) => x.id === a.value));
                cache.set(a.value, nid);
            }
            if (nid === null)
                (0, edit_1.removeRAttr)(a.owner, a.name);
            else
                a.owner.setAttributeNS(xml_1.NS.r, a.name, nid);
        }
    };
}
// ---------------------------------------------------------------------------
// スライド以外のパーツと presentation.xml
// ---------------------------------------------------------------------------
function sectionExt(root) {
    return (0, xml_1.kidsNamed)((0, xml_1.kid)(root, 'p:extLst'), 'p:ext').find((e) => (0, xml_1.attr)(e, 'uri') === SECTION_EXT_URI);
}
/** presentation.xml の関係のうち、エディタの側を残すもの（スライドへの関係と、mergeComments が扱うコメントの作成者への関係）。 */
function keepsLocalPresRel(r) {
    return r.type === package_1.REL.slide || (0, stripComments_1.isCommentRelType)(r.type);
}
/** presentation.xml の、スライドの並び（p:sldIdLst とセクション）とスライドへの関係を除いた形。 */
function presKey(r) {
    const p = (0, inherit_1.presentationPath)(r);
    const root = (0, package_1.rootEl)(r.dom(p)).cloneNode(true);
    (0, xml_1.remove)((0, xml_1.kid)(root, 'p:sldIdLst'));
    const sec = sectionExt(root);
    if (sec) {
        const lst = sec.parentNode;
        (0, xml_1.remove)(sec);
        if ((0, xml_1.kids)(lst).length === 0)
            (0, xml_1.remove)(lst);
    }
    const rels = (0, package_1.readRels)(r, p)
        .filter((x) => !keepsLocalPresRel(x))
        .map((x) => `${x.id}|${x.type}|${x.external ? 'ext:' : ''}${x.target}`)
        .sort();
    return `${(0, xml_1.serializeXml)(root)}\n${rels.join('\n')}`;
}
/** スライドとノートのパーツ（とその rels）。スライド以外のパーツのマージから除く。 */
function slideLikePaths(r) {
    const out = new Set();
    for (const s of (0, inherit_1.readPresentation)(r).slides) {
        out.add(s.path);
        const n = (0, parse_1.notesPathOf)(r, s.path);
        if (n)
            out.add(n);
    }
    return out;
}
/** presentation.xml をディスクの内容にする（スライドの並びとスライドへの関係は、エディタの今の内容を残す）。 */
function takeDiskPresentation(ctx) {
    const { txn, disk } = ctx;
    const presPath = (0, inherit_1.presentationPath)(txn);
    if ((0, inherit_1.presentationPath)(disk) !== presPath)
        throw new ExternalMergeUnsupported('ディスク上で presentation.xml の場所が変わっています');
    const lRoot = (0, package_1.rootEl)(txn.dom(presPath));
    const doc = (0, xml_1.parseXml)(disk.text(presPath));
    const root = (0, package_1.rootEl)(doc);
    const lSld = (0, xml_1.kid)(lRoot, 'p:sldIdLst');
    const dSld = (0, xml_1.kid)(root, 'p:sldIdLst');
    const newSld = lSld ? (0, xml_1.importClean)(doc, lSld) : undefined;
    if (dSld && newSld)
        root.replaceChild(newSld, dSld);
    else if (dSld)
        (0, xml_1.remove)(dSld);
    else if (newSld)
        (0, xml_1.insertChildInOrder)(root, newSld);
    const dSec = sectionExt(root);
    if (dSec)
        (0, xml_1.remove)(dSec);
    const lSec = sectionExt(lRoot);
    if (lSec) {
        let lst = (0, xml_1.kid)(root, 'p:extLst');
        if (!lst)
            lst = root.appendChild((0, xml_1.create)(doc, 'p:extLst'));
        lst.appendChild((0, xml_1.importClean)(doc, lSec));
    }
    // 関係：ディスクのスライド以外の関係 + エディタのスライドへの関係（ID が重なれば、スライドの側を振り直す）
    const dOther = (0, package_1.readRels)(disk, presPath).filter((x) => !keepsLocalPresRel(x));
    const lSlides = (0, package_1.readRels)(txn, presPath).filter(keepsLocalPresRel);
    const used = new Set(dOther.map((x) => x.id));
    const renamed = new Map();
    let n = 1;
    for (const r of lSlides) {
        if (!used.has(r.id)) {
            used.add(r.id);
            continue;
        }
        while (used.has(`rId${n}`))
            n++;
        renamed.set(r.id, `rId${n}`);
        used.add(`rId${n}`);
    }
    for (const s of (0, xml_1.kidsNamed)(newSld, 'p:sldId')) {
        const to = renamed.get((0, xml_1.attr)(s, 'r:id') ?? '');
        if (to)
            s.setAttributeNS(xml_1.NS.r, 'r:id', to);
    }
    const relsDoc = (0, xml_1.parseXml)(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="${xml_1.NS.rel}"></Relationships>`);
    const relsRoot = (0, package_1.rootEl)(relsDoc);
    for (const r of [...dOther, ...lSlides.map((x) => ({ ...x, id: renamed.get(x.id) ?? x.id }))]) {
        const el = relsDoc.createElementNS(xml_1.NS.rel, 'Relationship');
        el.setAttribute('Id', r.id);
        el.setAttribute('Type', r.type);
        el.setAttribute('Target', r.rawTarget);
        if (r.external)
            el.setAttribute('TargetMode', 'External');
        relsRoot.appendChild(el);
    }
    txn.put((0, package_1.relsPathOf)(presPath), (0, xml_1.serializeXml)(relsDoc));
    txn.put(presPath, (0, xml_1.serializeXml)(doc));
}
function mergeDeckParts(ctx) {
    const { txn, base, disk } = ctx;
    const presPath = (0, inherit_1.presentationPath)(txn);
    const skip = new Set([package_1.CT_PATH, presPath, (0, package_1.relsPathOf)(presPath)]);
    for (const r of [base, txn, disk])
        for (const p of slideLikePaths(r))
            skip.add(p);
    const isSkipped = (p) => skip.has(p) ||
        SLIDE_LIKE_PATH.test(p) ||
        (0, contentHash_1.isCommentPartPath)(p) ||
        (p.endsWith('.rels') && (skip.has((0, package_1.sourceOfRels)(p)) || SLIDE_LIKE_PATH.test((0, package_1.sourceOfRels)(p)) || (0, contentHash_1.isCommentPartPath)((0, package_1.sourceOfRels)(p))));
    const all = new Set([...base.paths(), ...txn.paths(), ...disk.paths()]);
    const take = [];
    const conflicts = [];
    for (const p of [...all].sort()) {
        if (isSkipped(p))
            continue;
        const inB = base.has(p);
        // 足した画像などは、それを参照する図形やスライドを取り込むときに中身で照合する（同じ名前で別の中身を足していることがある）
        if (!(0, package_1.isXmlPath)(p) && !inB)
            continue;
        if (samePart(disk, base, p) || samePart(txn, disk, p))
            continue;
        if (samePart(txn, base, p)) {
            // ディスクで消した画像は残す（エディタで足した図形が参照していることがある）
            if (!(0, package_1.isXmlPath)(p) && !disk.has(p))
                continue;
            take.push(p);
            continue;
        }
        if (METADATA_PATH.test(p))
            continue;
        conflicts.push(p);
    }
    // presentation.xml（スライドの並び以外）
    const pk = { b: presKey(base), l: presKey(txn), d: presKey(disk) };
    const presPick = pick3(pk.b, pk.l, pk.d);
    if (presPick === 'conflict')
        conflicts.push(presPath);
    let takePres = presPick === 'D';
    if (conflicts.length) {
        ctx.conflicts.push({ id: 'deck', kind: 'deck', reasons: ['deck'], parts: conflicts });
        if (choiceOf(ctx, 'deck') === 'disk') {
            for (const p of conflicts) {
                if (p === presPath)
                    takePres = true;
                else
                    take.push(p);
            }
        }
    }
    for (const p of take) {
        const data = disk.has(p) ? ((0, package_1.isXmlPath)(p) ? disk.text(p) : disk.bytes(p)) : null;
        if (data === null) {
            txn.delete(p);
            txn.removeOverride(p);
        }
        else
            txn.put(p, data);
    }
    // 取り込んだパーツが参照する、エディタにないパーツ（ディスクで足したレイアウトの画像など）もディスクから写す
    const queue = take.filter((p) => p.endsWith('.rels'));
    for (let i = 0; i < queue.length && i < 10_000; i++) {
        for (const r of (0, package_1.readRels)(txn, (0, package_1.sourceOfRels)(queue[i]))) {
            if (r.external || txn.has(r.target) || !disk.has(r.target))
                continue;
            txn.put(r.target, (0, package_1.isXmlPath)(r.target) ? disk.text(r.target) : disk.bytes(r.target));
            take.push(r.target);
            const rp = (0, package_1.relsPathOf)(r.target);
            if (disk.has(rp) && !txn.has(rp)) {
                txn.put(rp, disk.text(rp));
                queue.push(rp);
            }
        }
    }
    if (takePres)
        takeDiskPresentation(ctx);
    // 通知に数えるのは、利用者が変えたと分かるパーツだけ（ノートマスターは、ノートを初めて書いたときに作られる）
    const notesMachinery = new Set(take.filter((p) => /^ppt\/notesMasters\//.test(p)));
    for (const p of [...notesMachinery])
        for (const r of (0, package_1.readRels)(txn, p))
            notesMachinery.add(r.target);
    ctx.counts.other = take.filter((p) => !p.endsWith('.rels') && !notesMachinery.has(p)).length + (takePres && !notesMachinery.size ? 1 : 0);
}
/** エディタにあるのに Content Type のないパーツへ、ディスクの Content Type を写す（ディスクから取り込んだパーツ）。 */
function fixContentTypes(ctx) {
    const { txn, disk } = ctx;
    for (const p of txn.paths()) {
        if (p === package_1.CT_PATH || (0, package_1.contentTypeOf)(txn, p))
            continue;
        if (!disk.has(p))
            continue;
        const ct = (0, package_1.contentTypeOf)(disk, p);
        if (!ct)
            continue;
        const ext = (0, package_1.extname)(p);
        const byDefault = (0, xml_1.kids)((0, package_1.rootEl)(disk.dom(package_1.CT_PATH))).some((d) => d.localName === 'Default' && ((0, xml_1.attr)(d, 'Extension') ?? '').toLowerCase() === ext && (0, xml_1.attr)(d, 'ContentType') === ct);
        const overridden = (0, xml_1.kids)((0, package_1.rootEl)(disk.dom(package_1.CT_PATH))).some((o) => o.localName === 'Override' && ((0, xml_1.attr)(o, 'PartName') ?? '').toLowerCase() === `/${p}`.toLowerCase());
        if (overridden || !byDefault)
            txn.addOverride(p, ct);
        else
            txn.ensureDefault(ext, ct);
    }
}
// ---------------------------------------------------------------------------
// スライド
// ---------------------------------------------------------------------------
/** 3 者にあるスライドの、図形、枠、ノート、重なり順をマージする。 */
function mergeSlide(ctx, b, l, d) {
    const conflictId = `slide:${b.id}`;
    const reasons = new Set();
    const conflictKeys = [];
    const B = new Map(b.els.map((e) => [e.key, e]));
    const L = new Map(l.els.map((e) => [e.key, e]));
    const D = new Map(d.els.map((e) => [e.key, e]));
    // 図形ごとの結果：L はエディタのまま、D はディスクの要素、null は消す
    const picks = new Map();
    const conflictPicks = new Map();
    /** 両方が同じ ID で別の図形を足した（ディスクの側を、新しい ID で足す）。 */
    const extras = [];
    const keys = [...new Set([...l.els.map((e) => e.key), ...d.els.map((e) => e.key), ...b.els.map((e) => e.key)])];
    for (const key of keys) {
        const be = B.get(key);
        const le = L.get(key);
        const de = D.get(key);
        if (be) {
            if (le && de) {
                const p = pick3(be.canon, le.canon, de.canon);
                if (p === 'conflict')
                    conflictPicks.set(key, { local: 'L', disk: 'D' });
                else
                    picks.set(key, p);
            }
            else if (le) {
                if (le.canon === be.canon)
                    picks.set(key, null);
                else
                    conflictPicks.set(key, { local: 'L', disk: null });
            }
            else if (de) {
                if (de.canon === be.canon)
                    picks.set(key, null);
                else
                    conflictPicks.set(key, { local: null, disk: 'D' });
            }
            else
                picks.set(key, null);
        }
        else if (le && de) {
            picks.set(key, 'L');
            if (le.canon !== de.canon)
                extras.push(key);
        }
        else
            picks.set(key, le ? 'L' : de ? 'D' : null);
    }
    if (conflictPicks.size) {
        reasons.add('elements');
        conflictKeys.push(...conflictPicks.keys());
    }
    let shellPick = pick3(b.shell, l.shell, d.shell);
    if (shellPick === 'conflict')
        reasons.add('slide');
    let notesPick = pick3(b.notes, l.notes, d.notes);
    if (notesPick === 'conflict')
        reasons.add('notes');
    const order = mergeOrder(b.els.map((e) => e.key), l.els.map((e) => e.key), d.els.map((e) => e.key));
    if (order.conflict)
        reasons.add('order');
    const side = reasons.size ? choiceOf(ctx, conflictId) : 'local';
    if (reasons.size) {
        ctx.conflicts.push({ id: conflictId, kind: 'slide', slideId: b.id, reasons: [...reasons], ...(conflictKeys.length ? { elementKeys: conflictKeys } : {}) });
    }
    for (const [key, c] of conflictPicks)
        picks.set(key, side === 'disk' ? c.disk : c.local);
    if (shellPick === 'conflict')
        shellPick = side === 'disk' ? 'D' : 'L';
    if (notesPick === 'conflict')
        notesPick = side === 'disk' ? 'D' : 'L';
    const primary = order.conflict ? (side === 'disk' ? 'D' : 'L') : order.primary;
    const extraToken = (key) => `+${key}`;
    const present = new Set();
    for (const [key, p] of picks)
        if (p)
            present.add(key);
    for (const key of extras)
        present.add(extraToken(key));
    const listL = l.els.map((e) => e.key);
    const extraSet = new Set(extras);
    const listD = d.els.map((e) => (extraSet.has(e.key) ? extraToken(e.key) : e.key));
    const final = primary === 'L' ? buildOrder(listL, listD, present) : buildOrder(listD, listL, present);
    const fromDisk = [...picks.values()].some((p) => p === 'D') || extras.length > 0;
    const deletes = l.els.filter((e) => !picks.get(e.key));
    const reshape = fromDisk || deletes.length > 0 || shellPick === 'D' || !sameList(final, listL);
    if (!reshape && notesPick === 'L')
        return;
    ctx.counts.changed++;
    if (reshape)
        rebuildSlide(ctx, { l, d, D, picks, final, shellFromDisk: shellPick === 'D', deletes });
    if (notesPick === 'D')
        (0, slides_1.writeNotes)(ctx.txn, l.path, d.notes);
}
/** マージした結果で、エディタのスライドの図形（と、ディスクから採るならスライドの枠）を組み直す。 */
function rebuildSlide(ctx, m) {
    const { l, d } = m;
    const mapper = relMapper(ctx, l.path, d.path);
    const lRoot = (0, package_1.rootEl)(ctx.txn.dom(l.path));
    let doc;
    if (m.shellFromDisk) {
        doc = (0, xml_1.parseXml)(ctx.disk.text(d.path));
        const root = (0, package_1.rootEl)(doc);
        for (const k of shapeKids((0, elements_1.spTreeOf)(root)))
            (0, xml_1.remove)(k);
        dropCommentExts(root);
        // エディタのコメントへの参照とスライドの作成 ID は残す（コメントはこの後に mergeComments で取り込む）
        for (const ext of (0, xml_1.kidsNamed)((0, xml_1.kid)(lRoot, 'p:extLst'), 'p:ext').filter((e) => (0, xml_1.attr)(e, 'uri') === creationIds_1.URI_COMMENT_REL)) {
            let lst = (0, xml_1.kid)(root, 'p:extLst');
            if (!lst)
                lst = root.appendChild((0, xml_1.create)(doc, 'p:extLst'));
            lst.appendChild((0, xml_1.importClean)(doc, ext));
        }
        const cid = (0, creationIds_1.readSlideCreationId)(lRoot);
        if (cid !== undefined)
            (0, creationIds_1.writeSlideCreationId)(root, cid);
        mapper(root);
        const dLayout = (0, inherit_1.layoutPathOf)(ctx.disk, d.path);
        if (dLayout && dLayout !== (0, inherit_1.layoutPathOf)(ctx.txn, l.path)) {
            if (!ctx.txn.has(dLayout))
                throw new ExternalMergeUnsupported('ディスク上で、エディタにないレイアウトを使うように変えたスライドがあります');
            (0, slides_1.setLayoutRel)(ctx.txn, l.path, dLayout);
        }
    }
    else {
        doc = ctx.txn.edit(l.path);
    }
    const root = (0, package_1.rootEl)(doc);
    const tree = (0, elements_1.spTreeOf)(root);
    if (!tree)
        throw new ExternalMergeUnsupported('スライドの図形の一覧（spTree）がありません');
    // エディタの側の要素（枠をディスクから採ったときは、エディタの今の内容から写す）
    const localNodes = new Map(keyedShapes((0, elements_1.spTreeOf)(m.shellFromDisk ? lRoot : root)).map((x) => [x.key, x.el]));
    const nodes = new Map();
    for (const token of m.final) {
        if (token.startsWith('+'))
            continue;
        if (m.picks.get(token) === 'D') {
            const node = (0, xml_1.importClean)(doc, m.D.get(token).el);
            mapper(node);
            // エディタの図形の作成 ID（コメントのアンカー）を残す
            const local = localNodes.get(token);
            const lid = local ? (0, creationIds_1.readShapeCreationId)((0, inherit_1.cNvPrOf)(local)) : undefined;
            const cnv = (0, inherit_1.cNvPrOf)(node);
            if (lid && cnv)
                (0, creationIds_1.writeShapeCreationId)(cnv, lid);
            nodes.set(token, node);
        }
        else {
            const local = localNodes.get(token);
            nodes.set(token, m.shellFromDisk ? (0, xml_1.importClean)(doc, local) : local);
        }
    }
    // 両方が同じ ID で足した図形：ディスクの側の cNvPr@id を、スライドで使っていない値に振り直す
    let maxId = 0;
    const usedIds = new Set();
    const noteIds = (e) => {
        for (const c of [e, ...(0, xml_1.descendants)(e)]) {
            if (c.localName !== 'cNvPr')
                continue;
            const n = Number((0, xml_1.attr)(c, 'id'));
            if (!Number.isInteger(n))
                continue;
            usedIds.add(n);
            if (n > maxId)
                maxId = n;
        }
    };
    for (const k of (0, xml_1.kids)(tree))
        if (!(0, xml_1.isAny)(k, inherit_1.SHAPE_KINDS))
            noteIds(k);
    for (const n of nodes.values())
        noteIds(n);
    for (const token of m.final) {
        if (!token.startsWith('+'))
            continue;
        const node = (0, xml_1.importClean)(doc, m.D.get(token.slice(1)).el);
        mapper(node);
        (0, creationIds_1.dropShapeCreationIds)(node);
        for (const c of [node, ...(0, xml_1.descendants)(node)]) {
            if (c.localName !== 'cNvPr')
                continue;
            do
                maxId++;
            while (usedIds.has(maxId));
            usedIds.add(maxId);
            c.setAttribute('id', String(maxId));
        }
        nodes.set(token, node);
    }
    const anchor = (0, xml_1.kid)(tree, 'p:extLst') ?? null;
    for (const k of shapeKids(tree))
        (0, xml_1.remove)(k);
    for (const token of m.final)
        tree.insertBefore(nodes.get(token), anchor);
    const kept = new Set(m.final);
    const removed = new Set(m.deletes.map((e) => (0, xml_1.attr)((0, inherit_1.cNvPrOf)(e.el), 'id') ?? '').filter((x) => x && !kept.has(x)));
    (0, edit_1.cleanTiming)(root, removed);
    if (m.shellFromDisk)
        ctx.txn.put(l.path, (0, xml_1.serializeXml)(doc));
}
/** ディスクのスライドを、スライドの貼り付けと同じ方法で取り込む。取り込んだスライドの ID を返す。 */
function importDiskSlide(ctx, d) {
    const dt = new package_1.Txn(ctx.disk);
    let payload;
    try {
        payload = (0, slideClipboard_1.copySlides)(dt, [d.id]);
    }
    catch (e) {
        if (e instanceof types_1.OpRejectedError)
            throw new ExternalMergeUnsupported(`ディスク上で足したスライドを取り込めません（${e.message}）`);
        throw e;
    }
    finally {
        dt.rollback();
    }
    let res;
    try {
        res = (0, slideClipboard_1.applySlideClipboardOp)(ctx.txn, { type: 'pasteSlides', afterSlideId: null }, payload);
    }
    catch (e) {
        if (e instanceof types_1.OpRejectedError)
            throw new ExternalMergeUnsupported(`ディスク上で足したスライドを取り込めません（${e.message}）`);
        throw e;
    }
    const newId = res?.selectSlide;
    if (!newId)
        throw new ExternalMergeUnsupported('ディスク上で足したスライドを取り込めません');
    // エディタで使っていなければ、ディスクと同じ p:sldId@id にする（続くコメントの取り込みで同じスライドに付けるため）
    const ids = (0, inherit_1.readPresentation)(ctx.txn).slides.map((s) => s.id);
    if (!ids.includes(d.id) && Number.isInteger(Number(d.id)) && Number(d.id) >= 256 && Number(d.id) <= 2147483647) {
        renameSlideId(ctx.txn, newId, d.id);
        return d.id;
    }
    return newId;
}
function renameSlideId(txn, from, to) {
    const pres = (0, inherit_1.readPresentation)(txn);
    const root = (0, package_1.rootEl)(txn.edit(pres.path));
    for (const s of (0, xml_1.kidsNamed)((0, xml_1.kid)(root, 'p:sldIdLst'), 'p:sldId'))
        if ((0, xml_1.attr)(s, 'id') === from)
            s.setAttribute('id', to);
    for (const s of (0, xml_1.descendants)(root, 'p14:sldId'))
        if ((0, xml_1.attr)(s, 'id') === from)
            s.setAttribute('id', to);
}
function mergeSlides(ctx) {
    const { txn, base, disk } = ctx;
    const bIds = slideIdsByPath(base);
    const dIds = slideIdsByPath(disk);
    const lIds = slideIdsByPath(txn);
    const bS = (0, inherit_1.readPresentation)(base).slides;
    const lS = (0, inherit_1.readPresentation)(txn).slides;
    const dS = (0, inherit_1.readPresentation)(disk).slides;
    const B = new Map(bS.map((s) => [s.id, s]));
    const L = new Map(lS.map((s) => [s.id, s]));
    const D = new Map(dS.map((s) => [s.id, s]));
    if (Math.max(bS.length, lS.length, dS.length) > ctx.limits.slides)
        throw new ExternalMergeUnsupported('スライドが多すぎるため、マージできません');
    const bData = (id) => slideData(ctx, base, B.get(id), bIds);
    const lData = (id) => slideData(ctx, txn, L.get(id), lIds);
    const dData = (id) => slideData(ctx, disk, D.get(id), dIds);
    // 並びの衝突（変更を当てる前の 3 者の並びで決める）
    const order = mergeOrder(bS.map((s) => s.id), lS.map((s) => s.id), dS.map((s) => s.id));
    if (order.conflict)
        ctx.conflicts.push({ id: 'slideOrder', kind: 'slideOrder', reasons: ['slideOrder'] });
    const primary = order.conflict ? (choiceOf(ctx, 'slideOrder') === 'disk' ? 'D' : 'L') : order.primary;
    const toImport = [];
    const toDelete = [];
    /** ディスクの並びのスライド ID → エディタの ID（取り込んで振り直したもの、両方で足した別のスライド）。 */
    const diskToken = new Map();
    const ids = [...new Set([...lS.map((s) => s.id), ...dS.map((s) => s.id), ...bS.map((s) => s.id)])];
    for (const id of ids) {
        const inB = B.has(id);
        const inL = L.has(id);
        const inD = D.has(id);
        if (inB && inL && inD) {
            mergeSlide(ctx, bData(id), lData(id), dData(id));
        }
        else if (inB && inL) {
            // ディスクで消した
            if (sameSlide(bData(id), lData(id)))
                toDelete.push(id);
            else {
                ctx.conflicts.push({ id: `slide:${id}`, kind: 'slide', slideId: id, reasons: ['diskDeleted'] });
                if (choiceOf(ctx, `slide:${id}`) === 'disk')
                    toDelete.push(id);
            }
        }
        else if (inB && inD) {
            // エディタで消した
            if (!sameSlide(bData(id), dData(id))) {
                ctx.conflicts.push({ id: `slide:${id}`, kind: 'slide', slideId: id, reasons: ['localDeleted'] });
                if (choiceOf(ctx, `slide:${id}`) === 'disk')
                    toImport.push(id);
            }
        }
        else if (inL && inD) {
            // 両方が同じ ID で足した（どちらも最大値 + 1 を振る）。同じでなければ、ディスクの側を別のスライドとして足す
            if (!sameSlide(lData(id), dData(id))) {
                toImport.push(id);
                diskToken.set(id, `+${id}`);
            }
        }
        else if (inD) {
            toImport.push(id);
        }
    }
    for (const id of toImport) {
        const newId = importDiskSlide(ctx, D.get(id));
        if (newId !== id)
            ctx.slideIdMap.set(id, newId);
        diskToken.set(id, newId);
        ctx.counts.added++;
    }
    for (const id of toDelete) {
        try {
            (0, slides_1.applySlideOp)(txn, { type: 'deleteSlide', slideId: id });
        }
        catch (e) {
            if (e instanceof types_1.OpRejectedError)
                throw new ExternalMergeUnsupported(`スライドを消せません（${e.message}）`);
            throw e;
        }
        ctx.counts.deleted++;
    }
    // 並び：エディタの ID で組み立て、moveSlide で並べ替える（セクションの組み直しも moveSlide に任せる）
    const now = (0, inherit_1.readPresentation)(txn).slides.map((s) => s.id);
    const present = new Set(now);
    const listL = lS.map((s) => s.id);
    const listD = dS.map((s) => diskToken.get(s.id) ?? s.id).filter((x) => !x.startsWith('+'));
    const final = primary === 'L' ? buildOrder(listL, listD, present) : buildOrder(listD, listL, present);
    ctx.counts.moved = primary === 'D';
    const cur = [...now];
    final.forEach((id, i) => {
        if (cur[i] === id)
            return;
        (0, slides_1.applySlideOp)(txn, { type: 'moveSlide', slideId: id, toIndex: i });
        cur.splice(cur.indexOf(id), 1);
        cur.splice(i, 0, id);
    });
}
/**
 * base → disk のスライドの中身の変化を、local（txn）に 3 者マージする。コメントは扱わない（呼び出し側が続けて mergeComments を呼ぶ）。
 * choices がなければ、衝突はエディタの側を採る（衝突の一覧は report.conflicts に入る）。取り込めなければ ExternalMergeUnsupported を投げる。
 */
function mergeContent(txn, base, disk, choices, limits = exports.DEFAULT_MERGE_LIMITS) {
    const ctx = {
        limits,
        txn,
        base,
        disk,
        choices,
        conflicts: [],
        counts: { changed: 0, added: 0, deleted: 0, moved: false, other: 0 },
        resolvePart: (0, edit_1.partResolver)(txn, binaryParts(disk)),
        slideIdMap: new Map(),
    };
    mergeDeckParts(ctx);
    mergeSlides(ctx);
    fixContentTypes(ctx);
    return { conflicts: ctx.conflicts, counts: ctx.counts, slideIdMap: ctx.slideIdMap };
}
function binaryParts(r) {
    const out = {};
    for (const p of r.paths()) {
        if ((0, package_1.isXmlPath)(p))
            continue;
        const b = r.bytes(p);
        if (b)
            out[p] = b;
    }
    return out;
}
/** 「スライドの変更 2・追加 1・削除 1・並べ替え・スライド以外 1」（取り込んだものがなければ undefined）。 */
function summarizeContentMerge(c) {
    const parts = [];
    if (c.changed)
        parts.push(`スライドの変更 ${c.changed}`);
    if (c.added)
        parts.push(`追加 ${c.added}`);
    if (c.deleted)
        parts.push(`削除 ${c.deleted}`);
    if (c.moved)
        parts.push('並べ替え');
    if (c.other)
        parts.push(`スライド以外 ${c.other}`);
    return parts.length ? parts.join('・') : undefined;
}

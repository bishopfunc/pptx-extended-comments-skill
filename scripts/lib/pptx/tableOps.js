"use strict";
Object.defineProperty(exports, "__esModule", { value: true });
exports.TABLE_MSG = void 0;
exports.applyTableOp = applyTableOp;
const edit_1 = require("./edit.js");
const parse_1 = require("./parse.js");
const xml_1 = require("./xml.js");
exports.TABLE_MSG = {
    notTable: 'この要素は表ではありません',
    insertRowMerge: '縦に結合したセルの途中には行を挿入できません。先にセルの結合を解除してください',
    insertColMerge: '横に結合したセルの途中には列を挿入できません。先にセルの結合を解除してください',
    deleteRowMerge: '縦に結合したセルを含む行は削除できません。先にセルの結合を解除してください',
    deleteColMerge: '横に結合したセルを含む列は削除できません。先にセルの結合を解除してください',
    lastRow: '表の最後の行は削除できません。表を削除してください',
    lastCol: '表の最後の列は削除できません。表を削除してください',
    notMerged: '結合したセルではありません',
    notMergedInRange: '選んだセルに、結合したセルがありません',
    mergeOne: '結合するには 2 つ以上のセルを選んでください',
    mergeCrosses: '選んだ範囲の外にはみ出す結合したセルがあります。範囲を広げるか、先にセルの結合を解除してください',
    badCount: '削除する行（列）の数が正しくありません',
};
/** 行・列の識別子（PowerPoint 2016 以降が a:tr / a:gridCol の a:extLst に書く a16:rowId / a16:colId）の名前空間。 */
const A16 = 'http://schemas.microsoft.com/office/drawing/2014/main';
const MERGE_ATTRS = ['gridSpan', 'rowSpan', 'hMerge', 'vMerge'];
/** 操作する表（分岐ごと）。表でなければ・グループの中なら拒否する。 */
function targets(txn, elementId) {
    const f = (0, edit_1.findElement)(txn, elementId);
    if (f.ref.groups.length)
        (0, edit_1.reject)(edit_1.MSG.groupChild);
    const out = [];
    for (const b of (0, edit_1.branches)(f.ref.el)) {
        if (!(0, xml_1.is)(b, 'p:graphicFrame'))
            continue;
        const tbl = (0, xml_1.path)(b, 'a:graphic/a:graphicData/a:tbl');
        if (tbl)
            out.push({ frame: b, tbl });
    }
    if (!out.length)
        (0, edit_1.reject)(exports.TABLE_MSG.notTable);
    return out;
}
function rowsOf(tbl) {
    return (0, xml_1.kidsNamed)(tbl, 'a:tr');
}
function gridColsOf(tbl) {
    return (0, xml_1.kidsNamed)((0, xml_1.kid)(tbl, 'a:tblGrid'), 'a:gridCol');
}
function span(tc, name) {
    return Math.max(1, (0, xml_1.numAttr)(tc, name) ?? 1);
}
function checkIndex(n, size) {
    if (!Number.isInteger(n) || n < 0 || n >= size)
        (0, edit_1.reject)(edit_1.MSG.cellNotFound);
}
/** セルの範囲が整数で、表の格子の中にあるか。Webview から来た値なので、ここで確かめる（ADR-0019）。 */
function checkRange(tbl, r) {
    const ok = [r.row, r.col, r.rowEnd, r.colEnd].every((n) => Number.isInteger(n)) && r.row >= 0 && r.col >= 0 && r.rowEnd >= r.row && r.colEnd >= r.col;
    if (!ok || r.rowEnd >= rowsOf(tbl).length || r.colEnd >= gridColsOf(tbl).length)
        (0, edit_1.reject)(edit_1.MSG.cellNotFound);
}
/** 行（列）をまとめて消す数。省略したら 1。 */
function countOf(n) {
    if (n === undefined)
        return 1;
    if (!Number.isInteger(n) || n < 1)
        (0, edit_1.reject)(exports.TABLE_MSG.badCount);
    return n;
}
/** 範囲 r の中にある、行 row・列 col のセル（a:tc）。 */
function cellsIn(tbl, r) {
    const out = [];
    const rows = rowsOf(tbl);
    for (let row = r.row; row <= r.rowEnd; row++) {
        const tcs = (0, xml_1.kidsNamed)(rows[row], 'a:tc');
        for (let col = r.col; col <= r.colEnd; col++) {
            const tc = tcs[col];
            if (tc)
                out.push({ row, col, tc });
        }
    }
    return out;
}
/** 結合の起点のセル（gridSpan / rowSpan が 2 以上）と、その範囲。 */
function mergeOrigins(tbl) {
    const out = [];
    rowsOf(tbl).forEach((tr, row) => (0, xml_1.kidsNamed)(tr, 'a:tc').forEach((tc, col) => {
        if ((0, xml_1.boolAttr)(tc, 'hMerge') || (0, xml_1.boolAttr)(tc, 'vMerge'))
            return;
        const rows = span(tc, 'rowSpan');
        const cols = span(tc, 'gridSpan');
        if (rows > 1 || cols > 1)
            out.push({ row, col, rows, cols, tc });
    }));
    return out;
}
/** 行の境界 b（b 行目の上）が縦の結合を切るか。 */
function cutsRowMerge(tbl, b) {
    if (mergeOrigins(tbl).some((m) => m.row < b && b < m.row + m.rows))
        return true;
    return (0, xml_1.kidsNamed)(rowsOf(tbl)[b], 'a:tc').some((tc) => (0, xml_1.boolAttr)(tc, 'vMerge') === true);
}
/** 列の境界 b（b 列目の左）が横の結合を切るか。 */
function cutsColMerge(tbl, b) {
    if (mergeOrigins(tbl).some((m) => m.col < b && b < m.col + m.cols))
        return true;
    return rowsOf(tbl).some((tr) => (0, xml_1.boolAttr)((0, xml_1.kidsNamed)(tr, 'a:tc')[b], 'hMerge') === true);
}
/** 枠（p:graphicFrame の p:xfrm/a:ext）の大きさを変える。 */
function growFrame(frame, dcx, dcy) {
    const ext = (0, xml_1.path)(frame, 'p:xfrm/a:ext');
    if (!ext)
        return;
    if (dcx)
        (0, xml_1.setAttr)(ext, 'cx', (0, xml_1.emuSize)(((0, xml_1.numAttr)(ext, 'cx') ?? 0) + dcx));
    if (dcy)
        (0, xml_1.setAttr)(ext, 'cy', (0, xml_1.emuSize)(((0, xml_1.numAttr)(ext, 'cy') ?? 0) + dcy));
}
/** 複製した a:tr / a:gridCol の a16:rowId / a16:colId に、表の中で使われていない値を振る。 */
function freshIds(tbl, copy, local) {
    const isId = (e) => e.namespaceURI === A16 && e.localName === local;
    const targetsInCopy = (0, xml_1.descendants)(copy).filter(isId);
    if (!targetsInCopy.length)
        return;
    const used = new Set((0, xml_1.descendants)(tbl).filter(isId).map((e) => Number(e.getAttribute('val'))));
    const max = Math.max(0, ...[...used].filter(Number.isFinite));
    let next = max + 1;
    for (const e of targetsInCopy) {
        // 値は 32 ビットの符号なし整数。上限を超えたら、使われていない値を小さいほうから探す
        if (next > 4294967295) {
            next = 1;
            while (used.has(next))
                next++;
        }
        e.setAttribute('val', String(next));
        used.add(next);
        next++;
    }
}
/** セルの文字を空にする（a:bodyPr / a:lstStyle / a:tcPr は残し、最初の段落の a:pPr と書式だけの空の段落にする）。 */
function clearCellText(tc) {
    const tx = (0, xml_1.kid)(tc, 'a:txBody');
    if (!tx)
        return;
    const doc = tc.ownerDocument;
    const ps = (0, xml_1.kidsNamed)(tx, 'a:p');
    const first = ps[0];
    // 空の段落：最初の段落の a:pPr と、最初のランの a:rPr から作った a:endParaRPr（ランがなければ元の a:endParaRPr）
    const p = (0, xml_1.create)(doc, 'a:p');
    const pPr = (0, xml_1.kid)(first, 'a:pPr');
    if (pPr)
        p.appendChild(pPr.cloneNode(true));
    const firstRun = first ? (0, parse_1.runChildren)(first)[0] : undefined;
    const runRPr = (0, xml_1.kid)(firstRun, 'a:rPr');
    const ownEnd = (0, xml_1.kid)(first, 'a:endParaRPr');
    p.appendChild(runRPr || !ownEnd ? (0, edit_1.rPrToEndParaRPr)(doc, runRPr) : ownEnd.cloneNode(true));
    for (const x of ps)
        (0, xml_1.remove)(x);
    const extLst = (0, xml_1.kid)(tx, 'a:extLst');
    if (extLst)
        tx.insertBefore(p, extLst);
    else
        tx.appendChild(p);
}
/** セルを複製して空にする（結合を外し、a:bodyPr / a:lstStyle / a:tcPr は残す）。 */
function emptyCellFrom(tc) {
    const c = tc.cloneNode(true);
    for (const a of MERGE_ATTRS)
        c.removeAttribute(a);
    clearCellText(c);
    return c;
}
/** セルに文字（空でない a:t）があるか。 */
function hasText(tc) {
    const tx = (0, xml_1.kid)(tc, 'a:txBody');
    return !!tx && (0, xml_1.descendants)(tx).some((e) => (0, xml_1.is)(e, 'a:t') && (e.textContent ?? '') !== '');
}
/** 親の子 ref の前に入れる（ref がなければ a:extLst の前、それもなければ末尾）。 */
function insertAt(parent, el, ref) {
    const before = ref ?? (0, xml_1.kid)(parent, 'a:extLst');
    if (before)
        parent.insertBefore(el, before);
    else
        parent.appendChild(el);
}
// ---------------------------------------------------------------------------
// 行・列の挿入
// ---------------------------------------------------------------------------
function insertTableRow(txn, op) {
    const ts = targets(txn, op.elementId);
    for (const { tbl } of ts) {
        const rows = rowsOf(tbl);
        checkIndex(op.row, rows.length);
        const b = op.below ? op.row + 1 : op.row;
        if (b < rows.length && cutsRowMerge(tbl, b))
            (0, edit_1.reject)(exports.TABLE_MSG.insertRowMerge);
    }
    for (const { frame, tbl } of ts) {
        const rows = rowsOf(tbl);
        const ref = rows[op.row];
        const copy = ref.cloneNode(false);
        for (const k of (0, xml_1.kids)(ref))
            copy.appendChild((0, xml_1.is)(k, 'a:tc') ? emptyCellFrom(k) : k.cloneNode(true));
        freshIds(tbl, copy, 'rowId');
        insertAt(tbl, copy, rows[op.below ? op.row + 1 : op.row]);
        growFrame(frame, 0, (0, xml_1.numAttr)(ref, 'h') ?? 0);
    }
}
function insertTableColumn(txn, op) {
    const ts = targets(txn, op.elementId);
    for (const { tbl } of ts) {
        const cols = gridColsOf(tbl);
        checkIndex(op.col, cols.length);
        const b = op.right ? op.col + 1 : op.col;
        if (b < cols.length && cutsColMerge(tbl, b))
            (0, edit_1.reject)(exports.TABLE_MSG.insertColMerge);
    }
    for (const { frame, tbl } of ts) {
        const cols = gridColsOf(tbl);
        const b = op.right ? op.col + 1 : op.col;
        const refCol = cols[op.col];
        const gc = refCol.cloneNode(true);
        freshIds(tbl, gc, 'colId');
        insertAt((0, xml_1.kid)(tbl, 'a:tblGrid'), gc, cols[b]);
        for (const tr of rowsOf(tbl)) {
            const tcs = (0, xml_1.kidsNamed)(tr, 'a:tc');
            const ref = tcs[Math.min(op.col, tcs.length - 1)];
            if (!ref)
                continue;
            // a:tc の後ろには a:extLst しか来ないので、b 番目の a:tc の前（なければ a:extLst の前）に入れる
            insertAt(tr, emptyCellFrom(ref), tcs[b]);
        }
        growFrame(frame, (0, xml_1.numAttr)(refCol, 'w') ?? 0, 0);
    }
}
// ---------------------------------------------------------------------------
// 行・列の削除
// ---------------------------------------------------------------------------
function deleteTableRow(txn, op) {
    const ts = targets(txn, op.elementId);
    const n = countOf(op.count);
    const end = op.row + n; // 消す行は op.row〜end - 1
    for (const { tbl } of ts) {
        const rows = rowsOf(tbl);
        checkIndex(op.row, rows.length);
        checkIndex(end - 1, rows.length);
        if (n >= rows.length)
            (0, edit_1.reject)(exports.TABLE_MSG.lastRow);
        // 縦の結合が消す行の境目をまたぐなら消せない。結合が消す行の中に収まるなら一緒に消える。横の結合だけなら行ごと消えるので構わない
        if (cutsRowMerge(tbl, op.row) || (end < rows.length && cutsRowMerge(tbl, end)))
            (0, edit_1.reject)(exports.TABLE_MSG.deleteRowMerge);
    }
    for (const { frame, tbl } of ts) {
        const trs = rowsOf(tbl).slice(op.row, end);
        const h = trs.reduce((sum, tr) => sum + ((0, xml_1.numAttr)(tr, 'h') ?? 0), 0);
        for (const tr of trs)
            (0, xml_1.remove)(tr);
        growFrame(frame, 0, -h);
    }
}
function deleteTableColumn(txn, op) {
    const ts = targets(txn, op.elementId);
    const n = countOf(op.count);
    const end = op.col + n;
    for (const { tbl } of ts) {
        const cols = gridColsOf(tbl);
        checkIndex(op.col, cols.length);
        checkIndex(end - 1, cols.length);
        if (n >= cols.length)
            (0, edit_1.reject)(exports.TABLE_MSG.lastCol);
        if (cutsColMerge(tbl, op.col) || (end < cols.length && cutsColMerge(tbl, end)))
            (0, edit_1.reject)(exports.TABLE_MSG.deleteColMerge);
    }
    for (const { frame, tbl } of ts) {
        const gcs = gridColsOf(tbl).slice(op.col, end);
        const w = gcs.reduce((sum, gc) => sum + ((0, xml_1.numAttr)(gc, 'w') ?? 0), 0);
        for (const gc of gcs)
            (0, xml_1.remove)(gc);
        for (const tr of rowsOf(tbl))
            for (const tc of (0, xml_1.kidsNamed)(tr, 'a:tc').slice(op.col, end))
                (0, xml_1.remove)(tc);
        growFrame(frame, -w, 0);
    }
}
// ---------------------------------------------------------------------------
// 結合の解除
// ---------------------------------------------------------------------------
function unmergeTableCell(txn, op) {
    const ts = targets(txn, op.elementId);
    for (const { tbl } of ts) {
        const rows = rowsOf(tbl);
        checkIndex(op.row, rows.length);
        const tc = (0, xml_1.kidsNamed)(rows[op.row], 'a:tc')[op.col];
        if (!tc)
            (0, edit_1.reject)(edit_1.MSG.cellNotFound);
        if ((0, xml_1.boolAttr)(tc, 'hMerge') || (0, xml_1.boolAttr)(tc, 'vMerge') || (span(tc, 'gridSpan') === 1 && span(tc, 'rowSpan') === 1)) {
            (0, edit_1.reject)(exports.TABLE_MSG.notMerged);
        }
    }
    // 隠れていたセルを見せる（中身はそのまま。ふつうは空）
    for (const { tbl } of ts)
        unmergeIn(tbl, op.row, op.col);
}
/** 範囲の中に起点のある結合を、すべて解除する。 */
function unmergeTableCells(txn, op) {
    const ts = targets(txn, op.elementId);
    const inside = (m) => m.row >= op.range.row && m.row <= op.range.rowEnd && m.col >= op.range.col && m.col <= op.range.colEnd;
    for (const { tbl } of ts)
        checkRange(tbl, op.range);
    const origins = ts.map(({ tbl }) => mergeOrigins(tbl).filter(inside));
    if (!origins.some((o) => o.length))
        (0, edit_1.reject)(exports.TABLE_MSG.notMergedInRange);
    // 分岐ごとの表は同じ形なので、最初の表の起点で解除する（ほかの分岐で起点でなければ飛ばす）
    for (const m of origins.find((o) => o.length) ?? []) {
        for (const { tbl } of ts) {
            const tc = (0, xml_1.kidsNamed)(rowsOf(tbl)[m.row], 'a:tc')[m.col];
            if (!tc || (0, edit_1.isHiddenCell)(tc) || (span(tc, 'gridSpan') === 1 && span(tc, 'rowSpan') === 1))
                continue;
            unmergeIn(tbl, m.row, m.col);
        }
    }
}
/**
 * 1 つの表で、(row, col) を起点とする結合を解除する。
 * PowerPoint は 2 行目以降の左端のセルに vMerge と一緒に gridSpan も書く。残すと、見えたセルが横に広がるので、結合の属性はすべて外す。
 */
function unmergeIn(tbl, row, col) {
    const rows = rowsOf(tbl);
    const tc = (0, xml_1.kidsNamed)(rows[row], 'a:tc')[col];
    const nRows = span(tc, 'rowSpan');
    const nCols = span(tc, 'gridSpan');
    tc.removeAttribute('gridSpan');
    tc.removeAttribute('rowSpan');
    for (let r = row; r < Math.min(rows.length, row + nRows); r++) {
        const tcs = (0, xml_1.kidsNamed)(rows[r], 'a:tc');
        for (let c = col; c < Math.min(tcs.length, col + nCols); c++) {
            if (r === row && c === col)
                continue;
            for (const a of MERGE_ATTRS)
                tcs[c].removeAttribute(a);
        }
    }
}
// ---------------------------------------------------------------------------
// 結合
// ---------------------------------------------------------------------------
/**
 * 範囲のセルを 1 つに結合する。書き方は PowerPoint と同じ：起点に gridSpan / rowSpan、起点の行のほかのセルに hMerge、
 * 2 行目以降の左端のセルに vMerge（列が 2 つ以上なら gridSpan も）、それ以外のセルに hMerge と vMerge。
 * 文字は、結合で消えないように、読む順に左上のセルへ段落としてまとめ、ほかのセルは空にする。
 */
function mergeTableCells(txn, op) {
    const ts = targets(txn, op.elementId);
    const r = op.range;
    for (const { tbl } of ts) {
        checkRange(tbl, r);
        if (r.row === r.rowEnd && r.col === r.colEnd)
            (0, edit_1.reject)(exports.TABLE_MSG.mergeOne);
        // 範囲と一部だけ重なる結合があれば拒否する（範囲の中に収まる結合は、まとめて 1 つにする）
        for (const m of mergeOrigins(tbl)) {
            const overlaps = m.row <= r.rowEnd && m.row + m.rows - 1 >= r.row && m.col <= r.colEnd && m.col + m.cols - 1 >= r.col;
            const inside = m.row >= r.row && m.row + m.rows - 1 <= r.rowEnd && m.col >= r.col && m.col + m.cols - 1 <= r.colEnd;
            if (overlaps && !inside)
                (0, edit_1.reject)(exports.TABLE_MSG.mergeCrosses);
        }
    }
    const nRows = r.rowEnd - r.row + 1;
    const nCols = r.colEnd - r.col + 1;
    for (const { tbl } of ts) {
        const cells = cellsIn(tbl, r);
        const origin = cells.find((c) => c.row === r.row && c.col === r.col)?.tc;
        if (!origin)
            (0, edit_1.reject)(edit_1.MSG.cellNotFound);
        // 見えているセルの文字を、左上のセルの末尾へ段落として移す。左上が空なら、空の段落を残さない
        const others = cells.filter((c) => c.tc !== origin);
        const moving = others.filter((c) => !(0, edit_1.isHiddenCell)(c.tc) && hasText(c.tc));
        if (moving.length) {
            const tx = (0, edit_1.ensureCellTxBody)(origin);
            if (!hasText(origin))
                for (const p of (0, xml_1.kidsNamed)(tx, 'a:p'))
                    (0, xml_1.remove)(p);
            const extLst = (0, xml_1.kid)(tx, 'a:extLst');
            for (const c of moving) {
                for (const p of (0, xml_1.kidsNamed)((0, xml_1.kid)(c.tc, 'a:txBody'), 'a:p')) {
                    const copy = p.cloneNode(true);
                    if (extLst)
                        tx.insertBefore(copy, extLst);
                    else
                        tx.appendChild(copy);
                }
            }
        }
        for (const c of others) {
            clearCellText(c.tc);
            for (const a of MERGE_ATTRS)
                c.tc.removeAttribute(a);
            if (c.row === r.row)
                (0, xml_1.setAttr)(c.tc, 'hMerge', '1');
            else {
                if (c.col === r.col) {
                    if (nCols > 1)
                        (0, xml_1.setAttr)(c.tc, 'gridSpan', nCols);
                }
                else
                    (0, xml_1.setAttr)(c.tc, 'hMerge', '1');
                (0, xml_1.setAttr)(c.tc, 'vMerge', '1');
            }
        }
        for (const a of MERGE_ATTRS)
            origin.removeAttribute(a);
        if (nCols > 1)
            (0, xml_1.setAttr)(origin, 'gridSpan', nCols);
        if (nRows > 1)
            (0, xml_1.setAttr)(origin, 'rowSpan', nRows);
    }
}
// ---------------------------------------------------------------------------
// セルの文字の消去
// ---------------------------------------------------------------------------
/** 範囲の見えているセルの文字を消す（セルを選んで Delete。書式、余白、塗りは残す）。 */
function clearTableCells(txn, op) {
    const ts = targets(txn, op.elementId);
    for (const { tbl } of ts)
        checkRange(tbl, op.range);
    for (const { tbl } of ts) {
        for (const c of cellsIn(tbl, op.range))
            if (!(0, edit_1.isHiddenCell)(c.tc))
                clearCellText(c.tc);
    }
}
function applyTableOp(txn, op) {
    switch (op.type) {
        case 'insertTableRow':
            insertTableRow(txn, op);
            return { changes: [] };
        case 'insertTableColumn':
            insertTableColumn(txn, op);
            return { changes: [] };
        case 'deleteTableRow':
            deleteTableRow(txn, op);
            return { changes: [] };
        case 'deleteTableColumn':
            deleteTableColumn(txn, op);
            return { changes: [] };
        case 'unmergeTableCell':
            unmergeTableCell(txn, op);
            return { changes: [] };
        case 'unmergeTableCells':
            unmergeTableCells(txn, op);
            return { changes: [] };
        case 'mergeTableCells':
            mergeTableCells(txn, op);
            return { changes: [] };
        case 'clearTableCells':
            clearTableCells(txn, op);
            return { changes: [] };
        default:
            return undefined;
    }
}

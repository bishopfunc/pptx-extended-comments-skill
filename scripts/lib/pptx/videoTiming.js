"use strict";
Object.defineProperty(exports, "__esModule", { value: true });
exports.autoplaySpids = autoplaySpids;
// スライドの p:timing から、スライドショーでクリックなしに始まる動画を探す（設計書 9 章「スライドショー」の動画、ADR-0036）。
// 読み取り専用。分からない形はクリックで始まるものとみなす（勝手に音を出さないほうを選ぶ）。
const xml_1 = require("./xml.js");
/** 再生の命令（p:cmd@cmd）。PowerPoint は playFrom(秒)、古い形は play と書く。 */
function isPlayCmd(cmd) {
    return !!cmd && (cmd === 'play' || cmd.startsWith('playFrom'));
}
function condsOf(cTn) {
    return (0, xml_1.kids)((0, xml_1.kid)(cTn, 'p:stCondLst')).filter((c) => c.localName === 'cond');
}
/**
 * クリックなしに始まる動画の図形の ID（p:cNvPr@id）。次の 2 つの形を読む。
 * - 主の順序（nodeType="mainSeq"）の最初のまとまりがスライドの開始（evt="onBegin"）で始まり、その中の再生の命令が
 *   クリックの効果（nodeType="clickEffect"）でないもの。PowerPoint の「開始：自動」がこの形になる。
 * - p:video の p:cMediaNode の開始条件に delay="indefinite"（クリックを待つ）がなく、条件が 1 つ以上あるもの。
 */
function autoplaySpids(slideRoot) {
    const out = new Set();
    const timing = (0, xml_1.kid)(slideRoot, 'p:timing');
    if (!timing)
        return out;
    const all = (0, xml_1.descendants)(timing);
    for (const v of all) {
        if (v.localName !== 'video')
            continue;
        const node = (0, xml_1.kid)(v, 'p:cMediaNode');
        const conds = condsOf((0, xml_1.kid)(node, 'p:cTn'));
        const spid = (0, xml_1.attr)((0, xml_1.path)(node, 'p:tgtEl/p:spTgt'), 'spid');
        if (spid && conds.length > 0 && conds.every((c) => (0, xml_1.attr)(c, 'delay') !== 'indefinite'))
            out.add(spid);
    }
    const mainSeq = all.find((e) => e.localName === 'cTn' && (0, xml_1.attr)(e, 'nodeType') === 'mainSeq');
    const first = (0, xml_1.kids)((0, xml_1.kid)(mainSeq, 'p:childTnLst')).find((e) => e.localName === 'par');
    const group = (0, xml_1.kid)(first, 'p:cTn');
    if (!group || !condsOf(group).some((c) => (0, xml_1.attr)(c, 'evt') === 'onBegin'))
        return out;
    for (const cmd of (0, xml_1.descendants)(group, 'p:cmd')) {
        if (!isPlayCmd((0, xml_1.attr)(cmd, 'cmd')))
            continue;
        // 命令を含むいちばん近い効果（presetClass か nodeType のある p:cTn）がクリックの効果なら、クリックを待つ
        let effect = cmd.parentNode;
        while (effect && effect !== group && !(effect.localName === 'cTn' && ((0, xml_1.attr)(effect, 'nodeType') || (0, xml_1.attr)(effect, 'presetClass')))) {
            effect = effect.parentNode;
        }
        if (effect && effect !== group && (0, xml_1.attr)(effect, 'nodeType') === 'clickEffect')
            continue;
        const spid = (0, xml_1.attr)((0, xml_1.path)(cmd, 'p:cBhvr/p:tgtEl/p:spTgt'), 'spid');
        if (spid)
            out.add(spid);
    }
    return out;
}

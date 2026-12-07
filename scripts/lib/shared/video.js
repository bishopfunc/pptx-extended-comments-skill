"use strict";
Object.defineProperty(exports, "__esModule", { value: true });
exports.VIDEO_UNPLAYABLE_MESSAGE = exports.VIDEO_PLAY_MAX_BYTES = exports.PLAYABLE_EXT = exports.VIDEO_EXT = exports.VIDEO_MAX_LABEL = exports.VIDEO_MAX_BYTES = void 0;
exports.videoMimeOf = videoMimeOf;
exports.looksLikeVideo = looksLikeVideo;
exports.sniffVideo = sniffVideo;
exports.videoPartMime = videoPartMime;
exports.mayPlayInWebview = mayPlayInWebview;
// 動画の挿入（貼り付け、ドラッグ＆ドロップ）で受け付ける形式と大きさ（設計書 7 章「動画の追加」、ADR-0033）。
// Host（pptx への書き込みとメッセージの確認）と Webview（ファイルの振り分けと大きさの確認）の両方で使う。
const own_1 = require("./own.js");
/** 動画 1 つの上限。pptx を丸ごと undo の記録、版の履歴、Push のアップロードに持つため、画像（25 MB）より大きく 50 MB で止める（ADR-0033）。 */
exports.VIDEO_MAX_BYTES = 50 * 1024 * 1024;
/** 利用者に見せる上限（「50 MB まで」）。 */
exports.VIDEO_MAX_LABEL = `${exports.VIDEO_MAX_BYTES / 1024 / 1024} MB`;
/** pptx に書く拡張子。mov は QuickTime のまま書く（PowerPoint for Mac が書く形と同じ）。 */
exports.VIDEO_EXT = { 'video/mp4': 'mp4', 'video/quicktime': 'mov' };
const BY_EXT = { mp4: 'video/mp4', m4v: 'video/mp4', mov: 'video/quicktime' };
const BY_TYPE = {
    'video/mp4': 'video/mp4',
    'video/x-m4v': 'video/mp4',
    'video/quicktime': 'video/quicktime',
};
/** ファイルの型（なければ拡張子）から、受け付ける動画の形式を決める。対応しない形式なら undefined。 */
function videoMimeOf(file) {
    const t = file.type.toLowerCase();
    const byType = (0, own_1.own)(BY_TYPE, t);
    if (byType)
        return byType;
    if (t && t !== 'application/octet-stream')
        return undefined;
    return (0, own_1.own)(BY_EXT, /\.([a-z0-9]+)$/i.exec(file.name ?? '')?.[1]?.toLowerCase());
}
/** 動画のファイルに見えるか（型が video/ で始まるか、動画の拡張子）。対応しない動画を知らせるために使う。 */
function looksLikeVideo(file) {
    return file.type.toLowerCase().startsWith('video/') || /\.(mp4|m4v|mov|webm|avi|wmv|mkv|mpe?g|ogv)$/i.test(file.name ?? '');
}
/** ISO BMFF（mp4 と QuickTime）の最上位のボックスの種類で、動画の先頭として受け付けるもの。 */
const TOP_BOXES = new Set(['ftyp', 'moov', 'mdat', 'wide', 'free', 'skip', 'pnot']);
/**
 * バイト列の先頭が mp4 か QuickTime の形か。ftyp の主ブランドが "qt  " なら QuickTime、ほかの ftyp は mp4。
 * ftyp のない古い QuickTime（moov などで始まる）は QuickTime とみなす。形が違えば undefined。
 */
function sniffVideo(b) {
    if (b.length < 12)
        return undefined;
    const box = String.fromCharCode(b[4], b[5], b[6], b[7]);
    if (!TOP_BOXES.has(box))
        return undefined;
    if (box !== 'ftyp')
        return 'video/quicktime';
    const brand = String.fromCharCode(b[8], b[9], b[10], b[11]);
    return brand === 'qt  ' ? 'video/quicktime' : 'video/mp4';
}
// ---- 再生（設計書 9 章「動画の再生」、ADR-0036） ----
/** pptx の中の動画のパーツの拡張子から決める形式。 */
const PLAY_MIME_BY_EXT = {
    mp4: 'video/mp4',
    m4v: 'video/mp4',
    mov: 'video/quicktime',
    webm: 'video/webm',
    ogv: 'video/ogg',
    wmv: 'video/x-ms-wmv',
    avi: 'video/x-msvideo',
    asf: 'video/x-ms-asf',
    mpg: 'video/mpeg',
    mpeg: 'video/mpeg',
    mkv: 'video/x-matroska',
};
/** 動画のパーツの形式（拡張子から）。分からなければ application/octet-stream。 */
function videoPartMime(partPath) {
    return (0, own_1.own)(PLAY_MIME_BY_EXT, /\.([a-z0-9]+)$/i.exec(partPath)?.[1]?.toLowerCase()) ?? 'application/octet-stream';
}
/**
 * 再生のために書き出すファイルの拡張子（Webview が読める入れ物だけ）。Host がファイル名に使う。
 * QuickTime も mp4 と同じ ISO BMFF なので .mp4 で書き出す。VS Code が拡張子から返す型が video/quicktime だと、
 * Chromium が型で読むのをやめることがあるため（推測。本物の VS Code では確かめていない）。
 */
exports.PLAYABLE_EXT = { 'video/mp4': 'mp4', 'video/quicktime': 'mp4', 'video/webm': 'webm', 'video/ogg': 'ogv' };
/**
 * Chromium（VS Code の Electron を含む）が読める入れ物か。mov は mp4 と同じ ISO BMFF なので、中の符号化が H.264 などなら読める。
 * wmv、avi、mpeg、mkv などは Chromium が入れ物を読まないので、ファイルを書き出さずに「再生できません」と知らせる。
 */
function mayPlayInWebview(mime) {
    return (0, own_1.own)(exports.PLAYABLE_EXT, mime) !== undefined;
}
/** 再生のために書き出す動画のパーツの上限。zip の 1 ファイルの展開の上限（100 MB、src/pptx/zipLimits.ts）と同じ。 */
exports.VIDEO_PLAY_MAX_BYTES = 100 * 1024 * 1024;
/** 再生できないときに出す文言。 */
exports.VIDEO_UNPLAYABLE_MESSAGE = 'この動画はここでは再生できません';

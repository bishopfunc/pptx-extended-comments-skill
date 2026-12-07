"use strict";
// Push の後処理で、pptx の埋め込み動画を Google スライドの動画（ドライブの動画）に差し替えるための、Google の動きの仮定（ADR-0037、設計書 15 章 #12）。
// 本物では確かめていない。仮定が外れたら、このファイルと test/scenario/googleSim.ts の真似を直す（ほかの場所はこのファイルの関数だけを使う）。
// Host（src/sync/videos.ts、src/pptx/videos.ts）と、読み込み（src/pptx/parse.ts）・差分（src/shared/diff.ts）の両方で使うので、vscode にも Node にも依存しない。
Object.defineProperty(exports, "__esModule", { value: true });
exports.VIDEO_FOR_KEY = exports.VIDEO_SHA_KEY = void 0;
exports.renderedBox = renderedBox;
exports.boxTolerance = boxTolerance;
exports.hasPlacedVideo = hasPlacedVideo;
exports.matchCoverImages = matchCoverImages;
exports.videoPropertiesRequest = videoPropertiesRequest;
exports.isDriveFileId = isDriveFileId;
exports.driveVideoIdFromUrl = driveVideoIdFromUrl;
/** 描かれる箱：size に scale を掛け、translate だけ動かす（回転と傾きは見ない）。 */
function renderedBox(size, t) {
    if (!size)
        return undefined;
    const tr = t ?? { scaleX: 1, scaleY: 1, shearX: 0, shearY: 0, translateX: 0, translateY: 0 };
    return { x: tr.translateX, y: tr.translateY, cx: size.width * tr.scaleX, cy: size.height * tr.scaleY };
}
/** 位置と大きさのずれの許容：スライドの幅と高さの和の 2%（Pull のコメントの引き継ぎと同じ。設計書 10 章「Pull とコメント」）。 */
function boxTolerance(pageWidth, pageHeight) {
    return (pageWidth + pageHeight) * 0.02;
}
function boxDistance(a, b) {
    return Math.abs(a.x - b.x) + Math.abs(a.y - b.y) + Math.abs(a.cx - b.cx) + Math.abs(a.cy - b.cy);
}
/**
 * 同じ順のスライドの、同じ位置と大きさ（許容の中）に、同じドライブのファイルの動画がもうあるか。
 * 前の Push や Sync で差し替え済みの動画を、もう一度差し替えようとして「表紙がない」と誤って数えないために使う。
 */
function hasPlacedVideo(layout, v, videoId) {
    const page = layout.slides[v.slideIndex];
    if (!page)
        return false;
    const tol = boxTolerance(layout.pageWidth, layout.pageHeight);
    return page.elements.some((el) => {
        if (el.kind !== 'video' || el.videoId !== videoId)
            return false;
        const box = renderedBox(el.size, el.transform);
        return box !== undefined && boxDistance(box, v.box) <= tol;
    });
}
/**
 * 仮定 A1・A2（ADR-0037）：pptx を取り込むと、埋め込み動画は表紙の画像（Slides API の image の要素）になる。
 * スライドの順は pptx と同じで、表紙の画像は動画と同じ位置と大きさに置かれる。
 * そこで、videos[i] の表紙を、同じ順のスライドの image の要素のうち、位置と大きさがいちばん近いもの（許容の中）とする。
 * 同じスライドに動画が複数あれば、pptx の重なりの順に、まだ使っていない画像から選ぶ。
 * objectId は Google が振り直すと考え、pptx の cNvPr@id とは結びつけない。
 * スライドの枚数が違えば、どの表紙も対応づけない（取り込みの前提が崩れているため）。
 */
function matchCoverImages(layout, videos, pptxSlideCount) {
    if (layout.slides.length !== pptxSlideCount)
        return videos.map(() => 'slideCount');
    const tol = boxTolerance(layout.pageWidth, layout.pageHeight);
    const used = new Set();
    return videos.map((v) => {
        const page = layout.slides[v.slideIndex];
        if (!page)
            return 'notFound';
        let best;
        for (const el of page.elements) {
            if (el.kind !== 'image' || used.has(el.objectId))
                continue;
            const box = renderedBox(el.size, el.transform);
            if (!box)
                continue;
            const d = boxDistance(box, v.box);
            if (d <= tol && (!best || d < best.d))
                best = { id: el.objectId, d };
        }
        if (!best)
            return 'notFound';
        used.add(best.id);
        return best.id;
    });
}
/**
 * updateVideoProperties の videoProperties と fields（Slides API の参照の記載による。本物では確かめていない）。
 * start と end は動画の先頭からの秒の整数。pptx の終わりの切り詰めは「終わりから何ミリ秒」なので、
 * 動画の長さが分かるときだけ先頭からの秒に直して写す。写すものがなければ undefined。
 */
function videoPropertiesRequest(objectId, p) {
    const props = {};
    if (p.autoPlay)
        props.autoPlay = true;
    const start = p.startMs !== undefined && p.startMs > 0 ? Math.floor(p.startMs / 1000) : undefined;
    if (start !== undefined)
        props.start = start;
    if (p.trimEndMs !== undefined && p.trimEndMs > 0 && p.durationMs !== undefined) {
        const end = Math.ceil((p.durationMs - p.trimEndMs) / 1000);
        if (end > (start ?? 0))
            props.end = end;
    }
    if (p.mute)
        props.mute = true;
    const fields = Object.keys(props);
    if (fields.length === 0)
        return undefined;
    return { updateVideoProperties: { objectId, videoProperties: props, fields: fields.join(',') } };
}
/** Drive のファイル ID の形（英数字と - と _、10〜200 文字）。応答や書き出しから来る値は、この形のものだけを使う（ADR-0019）。 */
function isDriveFileId(v) {
    return typeof v === 'string' && /^[A-Za-z0-9_-]{10,200}$/.test(v);
}
/**
 * 仮定 A3（ADR-0037）：Google の書き出し（files.export の pptx）は、ドライブの動画を、サムネイルの画像（p:pic）に
 * ドライブの URL へのリンクを付けたものとして書く。リンクは、p:cNvPr の a:hlinkClick か、p:nvPr の a:videoFile r:link の外部の関係。
 * その URL からドライブのファイル ID を取り出す。ドライブのファイルの URL でなければ undefined。
 * 受け付ける形：https://drive.google.com/file/d/<id>/...、https://drive.google.com/open?id=<id>、https://drive.google.com/uc?id=<id>。
 */
function driveVideoIdFromUrl(url) {
    let u;
    try {
        u = new URL(url);
    }
    catch {
        return undefined;
    }
    if (u.protocol !== 'https:' || u.hostname.toLowerCase() !== 'drive.google.com' || u.username || u.password || u.port)
        return undefined;
    const m = /^\/file\/(?:u\/\d+\/)?d\/([^/]+)/.exec(u.pathname);
    const id = m ? m[1] : u.pathname === '/open' || u.pathname === '/uc' ? u.searchParams.get('id') : undefined;
    return isDriveFileId(id) ? id : undefined;
}
/** ドライブの動画のファイルに付ける appProperties の鍵（同じ動画の再利用と、作成が届いたかの確認に使う）。 */
exports.VIDEO_SHA_KEY = 'slidesSyncVideoSha256';
/** その動画を使う Google スライドのファイル ID。別の Google スライドの動画は再利用もゴミ箱への移動もしない。 */
exports.VIDEO_FOR_KEY = 'slidesSyncVideoFor';

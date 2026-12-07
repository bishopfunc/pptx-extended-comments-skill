"use strict";
Object.defineProperty(exports, "__esModule", { value: true });
exports.driveVideoIdOfPic = driveVideoIdOfPic;
// Google の書き出しで、ドライブの動画を表す p:pic から、ドライブのファイル ID を取り出す（ADR-0037。書き出しの形は仮定で、src/shared/slidesVideo.ts）。
// 読み込み（parse.ts）と Pull の動画の復元（videos.ts）の両方で使う。
const slidesVideo_1 = require("../shared/slidesVideo.js");
const package_1 = require("./package.js");
const xml_1 = require("./xml.js");
/** p:pic のリンク（a:hlinkClick か a:videoFile r:link の外部の関係）がドライブのファイルなら、その ID。 */
function driveVideoIdOfPic(r, part, pic) {
    const hlink = (0, xml_1.path)(pic, 'p:nvPicPr/p:cNvPr/a:hlinkClick');
    const videoFile = (0, xml_1.kid)((0, xml_1.path)(pic, 'p:nvPicPr/p:nvPr'), 'a:videoFile');
    for (const rid of [(0, xml_1.attr)(hlink, 'r:id'), (0, xml_1.attr)(videoFile, 'r:link')]) {
        if (!rid)
            continue;
        const rel = (0, package_1.relById)(r, part, rid);
        if (!rel?.external)
            continue;
        const id = (0, slidesVideo_1.driveVideoIdFromUrl)(rel.target);
        if (id)
            return id;
    }
    return undefined;
}

/**
 * Writes the decks `pnpm bench` measures to the gitignored recordings/bench/decks/.
 *
 *   small          an exported deck as committed (8 slides)
 *   text-heavy     60 slides of placeholder bullets and autofit text boxes
 *   image-heavy    40 slides of JPEG and PNG pictures, 24 distinct images
 *   many-slides    300 slides grown from an exported deck
 *   shapes-charts  40 slides of preset and custom shapes, groups and two charts
 *
 * Every deck is generated from repo sources, so nothing here needs a licence of
 * its own and no binary is committed.
 */
import JSZip from "jszip";
import { mkdirSync, readFileSync, writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { fileURLToPath } from "node:url";
import sharp from "sharp";

const HERE = dirname(fileURLToPath(import.meta.url));
const FIXTURES = join(HERE, "..", "..", "fixtures");
export const BENCH_DECKS_DIR = join(
  HERE,
  "..",
  "..",
  "recordings",
  "bench",
  "decks",
);

export const BENCH_DECKS = [
  "small",
  "text-heavy",
  "image-heavy",
  "many-slides",
  "shapes-charts",
] as const;

const DATE = new Date("2026-01-01T00:00:00Z");

const XML_DECL = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n';
const A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main";
const R_NS =
  "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const P_NS = "http://schemas.openxmlformats.org/presentationml/2006/main";
const C_NS = "http://schemas.openxmlformats.org/drawingml/2006/chart";
const REL = R_NS;
const NS = `xmlns:a="${A_NS}" xmlns:r="${R_NS}" xmlns:p="${P_NS}"`;
const GRP_SP_PR = `<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>`;

interface SlideSpec {
  xml: string;
  rels?: { id: string; type: string; target: string }[];
}

interface PackageSpec {
  slides: SlideSpec[];
  media?: Map<string, Uint8Array>;
  charts?: Map<string, string>;
}

const THEME =
  XML_DECL +
  `<a:theme xmlns:a="${A_NS}" name="Bench">
<a:themeElements>
<a:clrScheme name="Bench">
<a:dk1><a:sysClr val="windowText" lastClr="000000"/></a:dk1><a:lt1><a:sysClr val="window" lastClr="FFFFFF"/></a:lt1>
<a:dk2><a:srgbClr val="44546A"/></a:dk2><a:lt2><a:srgbClr val="E7E6E6"/></a:lt2>
<a:accent1><a:srgbClr val="4472C4"/></a:accent1><a:accent2><a:srgbClr val="ED7D31"/></a:accent2>
<a:accent3><a:srgbClr val="A5A5A5"/></a:accent3><a:accent4><a:srgbClr val="FFC000"/></a:accent4>
<a:accent5><a:srgbClr val="5B9BD5"/></a:accent5><a:accent6><a:srgbClr val="70AD47"/></a:accent6>
<a:hlink><a:srgbClr val="0563C1"/></a:hlink><a:folHlink><a:srgbClr val="954F72"/></a:folHlink>
</a:clrScheme>
<a:fontScheme name="Bench">
<a:majorFont><a:latin typeface="Calibri Light"/><a:ea typeface=""/><a:cs typeface=""/></a:majorFont>
<a:minorFont><a:latin typeface="Calibri"/><a:ea typeface=""/><a:cs typeface=""/></a:minorFont>
</a:fontScheme>
<a:fmtScheme name="Bench">
<a:fillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:fillStyleLst>
<a:lnStyleLst><a:ln w="6350"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln><a:ln w="12700"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln><a:ln w="19050"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln></a:lnStyleLst>
<a:effectStyleLst><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst><a:outerShdw blurRad="57150" dist="19050" dir="5400000" algn="ctr" rotWithShape="0"><a:srgbClr val="000000"><a:alpha val="63000"/></a:srgbClr></a:outerShdw></a:effectLst></a:effectStyle></a:effectStyleLst>
<a:bgFillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:bgFillStyleLst>
</a:fmtScheme>
</a:themeElements>
</a:theme>`;

function placeholder(
  id: number,
  name: string,
  ph: string,
  xfrm: string,
  body = "<a:p><a:endParaRPr/></a:p>",
): string {
  return `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="${name}"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr>${ph}</p:nvPr></p:nvSpPr><p:spPr>${xfrm}</p:spPr><p:txBody><a:bodyPr/><a:lstStyle/>${body}</p:txBody></p:sp>`;
}

function xfrm(x: number, y: number, cx: number, cy: number, rot = 0): string {
  return `<a:xfrm${rot ? ` rot="${rot}"` : ""}><a:off x="${x}" y="${y}"/><a:ext cx="${cx}" cy="${cy}"/></a:xfrm>`;
}

const LEVELS = [0, 1, 2]
  .map(
    (lvl) =>
      `<a:lvl${lvl + 1}pPr marL="${228600 + lvl * 457200}" indent="-228600"><a:lnSpc><a:spcPct val="90000"/></a:lnSpc><a:spcBef><a:spcPts val="${1000 - lvl * 200}"/></a:spcBef><a:buFont typeface="Arial"/><a:buChar char="${["•", "–", "»"][lvl]}"/><a:defRPr sz="${2800 - lvl * 400}" kern="1200"><a:solidFill><a:schemeClr val="tx1"/></a:solidFill><a:latin typeface="+mn-lt"/></a:defRPr></a:lvl${lvl + 1}pPr>`,
  )
  .join("");

const SLIDE_MASTER =
  XML_DECL +
  `<p:sldMaster ${NS}>
<p:cSld><p:bg><p:bgPr><a:gradFill><a:gsLst><a:gs pos="0"><a:schemeClr val="bg1"/></a:gs><a:gs pos="100000"><a:schemeClr val="bg2"><a:lumMod val="95000"/></a:schemeClr></a:gs></a:gsLst><a:lin ang="5400000" scaled="0"/></a:gradFill><a:effectLst/></p:bgPr></p:bg>
<p:spTree>${GRP_SP_PR}
${placeholder(2, "Title Placeholder 1", '<p:ph type="title"/>', xfrm(838200, 365125, 10515600, 1325563))}
${placeholder(3, "Text Placeholder 2", '<p:ph type="body" idx="1"/>', xfrm(838200, 1825625, 10515600, 4351338))}
<p:sp><p:nvSpPr><p:cNvPr id="4" name="Footer bar"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr>${xfrm(0, 6583680, 12192000, 274320)}<a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:solidFill><a:schemeClr val="accent1"/></a:solidFill><a:ln><a:noFill/></a:ln></p:spPr></p:sp>
</p:spTree></p:cSld>
<p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/>
<p:sldLayoutIdLst><p:sldLayoutId id="2147483649" r:id="rId1"/></p:sldLayoutIdLst>
<p:txStyles>
<p:titleStyle><a:lvl1pPr algn="l"><a:lnSpc><a:spcPct val="90000"/></a:lnSpc><a:defRPr sz="4400" kern="1200"><a:solidFill><a:schemeClr val="tx1"/></a:solidFill><a:latin typeface="+mj-lt"/></a:defRPr></a:lvl1pPr></p:titleStyle>
<p:bodyStyle>${LEVELS}</p:bodyStyle>
<p:otherStyle><a:lvl1pPr><a:defRPr sz="1800"><a:solidFill><a:schemeClr val="tx1"/></a:solidFill><a:latin typeface="+mn-lt"/></a:defRPr></a:lvl1pPr></p:otherStyle>
</p:txStyles>
</p:sldMaster>`;

const SLIDE_LAYOUT =
  XML_DECL +
  `<p:sldLayout ${NS} type="obj" preserve="1">
<p:cSld name="Title and Content"><p:spTree>${GRP_SP_PR}
${placeholder(2, "Title 1", '<p:ph type="title"/>', "")}
${placeholder(3, "Content Placeholder 2", '<p:ph idx="1"/>', "")}
</p:spTree></p:cSld>
<p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>
</p:sldLayout>`;

function slideXml(shapes: string): string {
  return (
    XML_DECL +
    `<p:sld ${NS}><p:cSld><p:spTree>${GRP_SP_PR}
${shapes}
</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sld>`
  );
}

function rels(entries: { id: string; type: string; target: string }[]): string {
  return (
    XML_DECL +
    `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${entries
      .map(
        (entry) =>
          `<Relationship Id="${entry.id}" Type="${REL}/${entry.type}" Target="${entry.target}"/>`,
      )
      .join("")}</Relationships>`
  );
}

// Fixed entry dates, including the folders JSZip adds, keep the bytes reproducible.
function generate(zip: JSZip): Promise<Uint8Array> {
  zip.forEach((_, file) => {
    file.date = DATE;
  });
  return zip.generateAsync({ type: "uint8array", compression: "DEFLATE" });
}

async function writePackage(spec: PackageSpec): Promise<Uint8Array> {
  const n = spec.slides.length;
  const zip = new JSZip();
  const chartOverrides = [...(spec.charts?.keys() ?? [])]
    .map(
      (path) =>
        `<Override PartName="/${path}" ContentType="application/vnd.openxmlformats-officedocument.drawingml.chart+xml"/>`,
    )
    .join("");
  zip.file(
    "[Content_Types].xml",
    XML_DECL +
      `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Default Extension="jpeg" ContentType="image/jpeg"/><Default Extension="png" ContentType="image/png"/>
<Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/>
<Override PartName="/ppt/slideMasters/slideMaster1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideMaster+xml"/>
<Override PartName="/ppt/slideLayouts/slideLayout1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml"/>
${Array.from({ length: n }, (_, i) => `<Override PartName="/ppt/slides/slide${i + 1}.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>`).join("")}
${chartOverrides}
<Override PartName="/ppt/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/>
</Types>`,
  );
  zip.file(
    "_rels/.rels",
    rels([
      { id: "rId1", type: "officeDocument", target: "ppt/presentation.xml" },
    ]),
  );
  zip.file(
    "ppt/presentation.xml",
    XML_DECL +
      `<p:presentation ${NS}>
<p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rId1"/></p:sldMasterIdLst>
<p:sldIdLst>${Array.from({ length: n }, (_, i) => `<p:sldId id="${256 + i}" r:id="rId${2 + i}"/>`).join("")}</p:sldIdLst>
<p:sldSz cx="12192000" cy="6858000"/><p:notesSz cx="6858000" cy="9144000"/>
</p:presentation>`,
  );
  zip.file(
    "ppt/_rels/presentation.xml.rels",
    rels([
      {
        id: "rId1",
        type: "slideMaster",
        target: "slideMasters/slideMaster1.xml",
      },
      ...Array.from({ length: n }, (_, i) => ({
        id: `rId${2 + i}`,
        type: "slide",
        target: `slides/slide${i + 1}.xml`,
      })),
      { id: `rId${2 + n}`, type: "theme", target: "theme/theme1.xml" },
    ]),
  );
  zip.file("ppt/theme/theme1.xml", THEME);
  zip.file("ppt/slideMasters/slideMaster1.xml", SLIDE_MASTER);
  zip.file(
    "ppt/slideMasters/_rels/slideMaster1.xml.rels",
    rels([
      {
        id: "rId1",
        type: "slideLayout",
        target: "../slideLayouts/slideLayout1.xml",
      },
      { id: "rId2", type: "theme", target: "../theme/theme1.xml" },
    ]),
  );
  zip.file("ppt/slideLayouts/slideLayout1.xml", SLIDE_LAYOUT);
  zip.file(
    "ppt/slideLayouts/_rels/slideLayout1.xml.rels",
    rels([
      {
        id: "rId1",
        type: "slideMaster",
        target: "../slideMasters/slideMaster1.xml",
      },
    ]),
  );
  spec.slides.forEach((slide, i) => {
    zip.file(`ppt/slides/slide${i + 1}.xml`, slide.xml);
    zip.file(
      `ppt/slides/_rels/slide${i + 1}.xml.rels`,
      rels([
        {
          id: "rId1",
          type: "slideLayout",
          target: "../slideLayouts/slideLayout1.xml",
        },
        ...(slide.rels ?? []),
      ]),
    );
  });
  for (const [path, bytes] of spec.media ?? []) zip.file(path, bytes);
  for (const [path, xml] of spec.charts ?? []) zip.file(path, xml);
  return generate(zip);
}

const WORDS =
  "revenue growth segment quarterly forecast pipeline retention churn margin operating cohort expansion region market product launch customer acquisition velocity strategy roadmap initiative budget hiring platform partner"
    .split(" ")
    .filter(Boolean);

function sentence(seed: number, length: number): string {
  return Array.from(
    { length },
    (_, i) => WORDS[(seed * 7 + i * 13) % WORDS.length],
  ).join(" ");
}

function run(text: string, props = ""): string {
  return `<a:r><a:rPr lang="en-US" dirty="0"${props}/><a:t>${text}</a:t></a:r>`;
}

function textHeavySlide(index: number): SlideSpec {
  const bullets = Array.from({ length: 10 }, (_, p) => {
    const lvl = p % 3;
    return `<a:p><a:pPr lvl="${lvl}"/>${run(sentence(index + p, 6))}${run(` ${sentence(index * 3 + p, 4)}`, ' b="1"')}${run(` ${sentence(p, 5)}.`, ' i="1"')}</a:p>`;
  }).join("");
  const boxes = Array.from({ length: 4 }, (_, b) => {
    const paragraphs = Array.from(
      { length: 5 },
      (_, p) =>
        `<a:p><a:pPr algn="${["l", "ctr", "r", "just"][p % 4]}"/>${run(sentence(index + b + p, 9), ` sz="${1200 + (p % 3) * 200}"`)}<a:r><a:rPr lang="en-US" sz="1100"><a:solidFill><a:schemeClr val="accent${(b % 6) + 1}"><a:lumMod val="75000"/></a:schemeClr></a:solidFill></a:rPr><a:t> ${sentence(b * 5 + p, 3)}</a:t></a:r></a:p>`,
    ).join("");
    return `<p:sp><p:nvSpPr><p:cNvPr id="${10 + b}" name="TextBox ${b}"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr><p:spPr>${xfrm(838200 + (b % 2) * 5334000, 4572000 + Math.floor(b / 2) * 914400, 5181600, 868680)}<a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/></p:spPr><p:txBody><a:bodyPr wrap="square"><a:normAutofit fontScale="85000" lnSpcReduction="10000"/></a:bodyPr><a:lstStyle/>${paragraphs}</p:txBody></p:sp>`;
  }).join("");
  return {
    xml: slideXml(
      placeholder(
        2,
        "Title 1",
        '<p:ph type="title"/>',
        "",
        `<a:p>${run(`Section ${index + 1}: ${sentence(index, 4)}`)}</a:p>`,
      ) +
        placeholder(
          3,
          "Content Placeholder 2",
          '<p:ph idx="1"/>',
          xfrm(838200, 1600200, 10515600, 2834640),
          bullets,
        ).replace("<a:bodyPr/>", "<a:bodyPr><a:normAutofit/></a:bodyPr>") +
        boxes,
    ),
  };
}

// Seeded, so every run writes the same images and the pixel diff stays meaningful.
function seededNoise(width: number, height: number, seed: number): Buffer {
  const bytes = Buffer.alloc(width * height * 3);
  let state = seed;
  for (let i = 0; i < bytes.length; i++) {
    state = (Math.imul(state, 1664525) + 1013904223) >>> 0;
    bytes[i] = (state >>> 24) % 36;
  }
  return bytes;
}

async function makeImages(count: number): Promise<Map<string, Uint8Array>> {
  const media = new Map<string, Uint8Array>();
  for (let i = 0; i < count; i++) {
    const hue = (i * 47) % 360;
    const svg = `<svg xmlns="http://www.w3.org/2000/svg" width="1600" height="1000">
<defs><linearGradient id="g" x1="0" y1="0" x2="1" y2="1"><stop offset="0" stop-color="hsl(${hue},70%,55%)"/><stop offset="1" stop-color="hsl(${(hue + 120) % 360},60%,25%)"/></linearGradient>
<radialGradient id="r"><stop offset="0" stop-color="white" stop-opacity="0.8"/><stop offset="1" stop-color="white" stop-opacity="0"/></radialGradient></defs>
<rect width="1600" height="1000" fill="url(#g)"/>
${Array.from({ length: 12 }, (_, c) => `<circle cx="${(c * 137 + i * 61) % 1600}" cy="${(c * 89 + i * 37) % 1000}" r="${60 + ((c * 31) % 180)}" fill="url(#r)"/>`).join("")}
</svg>`;
    const noise = await sharp(seededNoise(1600, 1000, i + 1), {
      raw: { width: 1600, height: 1000, channels: 3 },
    })
      .png()
      .toBuffer();
    const base = await sharp(Buffer.from(svg))
      .composite([{ input: noise, blend: "add" }])
      .png()
      .toBuffer();
    const isPng = i % 4 === 3;
    const bytes = isPng
      ? await sharp(base).resize(800, 500).png().toBuffer()
      : await sharp(base).jpeg({ quality: 82 }).toBuffer();
    media.set(`ppt/media/image${i + 1}.${isPng ? "png" : "jpeg"}`, bytes);
  }
  return media;
}

function pictureXml(id: number, relId: string, frame: string): string {
  return `<p:pic><p:nvPicPr><p:cNvPr id="${id}" name="Picture ${id}"/><p:cNvPicPr><a:picLocks noChangeAspect="1"/></p:cNvPicPr><p:nvPr/></p:nvPicPr><p:blipFill><a:blip r:embed="${relId}"/><a:stretch><a:fillRect/></a:stretch></p:blipFill><p:spPr>${frame}<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:pic>`;
}

async function imageHeavy(): Promise<Uint8Array> {
  const media = await makeImages(24);
  const paths = [...media.keys()];
  const slides = Array.from({ length: 40 }, (_, s): SlideSpec => {
    const pictures = Array.from({ length: 4 }, (_, p) => {
      const path = paths[(s * 4 + p) % paths.length];
      return {
        rel: {
          id: `rId${p + 2}`,
          type: "image",
          target: `../media/${path.split("/").pop()}`,
        },
        xml: pictureXml(
          10 + p,
          `rId${p + 2}`,
          xfrm(
            457200 + (p % 2) * 5715000,
            1554480 + Math.floor(p / 2) * 2560320,
            5486400,
            2468880,
          ),
        ),
      };
    });
    return {
      xml: slideXml(
        placeholder(
          2,
          "Title 1",
          '<p:ph type="title"/>',
          "",
          `<a:p>${run(`Gallery ${s + 1}`)}</a:p>`,
        ) + pictures.map((picture) => picture.xml).join(""),
      ),
      rels: pictures.map((picture) => picture.rel),
    };
  });
  return writePackage({ slides, media });
}

const PRESETS = [
  "roundRect",
  "ellipse",
  "hexagon",
  "rightArrow",
  "star5",
  "pie",
  "cloud",
  "wedgeRoundRectCallout",
  "chevron",
  "donut",
  "flowChartDocument",
  "heart",
];

function shapeXml(id: number, slot: number, x: number, y: number): string {
  const preset = PRESETS[slot % PRESETS.length];
  const fill =
    slot % 3 === 0
      ? `<a:gradFill rotWithShape="1"><a:gsLst><a:gs pos="0"><a:schemeClr val="accent${(slot % 6) + 1}"><a:tint val="60000"/><a:satMod val="160000"/></a:schemeClr></a:gs><a:gs pos="100000"><a:schemeClr val="accent${((slot + 1) % 6) + 1}"><a:shade val="80000"/></a:schemeClr></a:gs></a:gsLst><a:lin ang="${(slot % 8) * 2700000}" scaled="1"/></a:gradFill>`
      : `<a:solidFill><a:schemeClr val="accent${(slot % 6) + 1}"><a:alpha val="${70000 + (slot % 3) * 10000}"/></a:schemeClr></a:solidFill>`;
  const effect =
    slot % 2 === 0
      ? `<a:effectLst><a:outerShdw blurRad="76200" dist="38100" dir="2700000" algn="tl" rotWithShape="0"><a:prstClr val="black"><a:alpha val="40000"/></a:prstClr></a:outerShdw></a:effectLst>`
      : "";
  return `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="Shape ${id}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr>${xfrm(x, y, 1188720, 777240, (slot % 5) * 600000)}<a:prstGeom prst="${preset}"><a:avLst/></a:prstGeom>${fill}<a:ln w="${12700 * ((slot % 3) + 1)}"${slot % 4 === 1 ? ' cap="rnd"' : ""}><a:solidFill><a:schemeClr val="dk2"/></a:solidFill>${slot % 4 === 1 ? '<a:prstDash val="dash"/>' : ""}</a:ln>${effect}</p:spPr><p:style><a:lnRef idx="1"><a:schemeClr val="accent1"/></a:lnRef><a:fillRef idx="1"><a:schemeClr val="accent1"/></a:fillRef><a:effectRef idx="0"><a:schemeClr val="accent1"/></a:effectRef><a:fontRef idx="minor"><a:schemeClr val="lt1"/></a:fontRef></p:style><p:txBody><a:bodyPr anchor="ctr"/><a:lstStyle/><a:p><a:pPr algn="ctr"/>${run(preset, ' sz="1000"')}</a:p></p:txBody></p:sp>`;
}

function customShapeXml(id: number, x: number, y: number): string {
  return `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="Freeform ${id}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr>${xfrm(x, y, 1371600, 914400)}<a:custGeom><a:avLst/><a:gdLst/><a:ahLst/><a:cxnLst/><a:rect l="0" t="0" r="r" b="b"/><a:pathLst><a:path w="1371600" h="914400"><a:moveTo><a:pt x="0" y="914400"/></a:moveTo><a:cubicBezTo><a:pt x="228600" y="0"/><a:pt x="685800" y="0"/><a:pt x="685800" y="457200"/></a:cubicBezTo><a:cubicBezTo><a:pt x="685800" y="914400"/><a:pt x="1143000" y="914400"/><a:pt x="1371600" y="0"/></a:cubicBezTo><a:lnTo><a:pt x="1371600" y="914400"/></a:lnTo><a:close/></a:path></a:pathLst></a:custGeom><a:solidFill><a:schemeClr val="accent4"/></a:solidFill><a:ln w="19050"><a:solidFill><a:schemeClr val="accent2"/></a:solidFill></a:ln></p:spPr></p:sp>`;
}

function chartFrame(id: number, relId: string, frame: string): string {
  return `<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="${id}" name="Chart ${id}"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr>${frame.replace(/a:xfrm/g, "p:xfrm")}<a:graphic><a:graphicData uri="${C_NS}"><c:chart xmlns:c="${C_NS}" r:id="${relId}"/></a:graphicData></a:graphic></p:graphicFrame>`;
}

function series(
  index: number,
  name: string,
  categories: string[],
  values: number[],
): string {
  const cats = categories
    .map((cat, i) => `<c:pt idx="${i}"><c:v>${cat}</c:v></c:pt>`)
    .join("");
  const vals = values
    .map((value, i) => `<c:pt idx="${i}"><c:v>${value}</c:v></c:pt>`)
    .join("");
  return `<c:ser><c:idx val="${index}"/><c:order val="${index}"/><c:tx><c:v>${name}</c:v></c:tx><c:spPr><a:solidFill><a:schemeClr val="accent${index + 1}"/></a:solidFill></c:spPr><c:cat><c:strLit><c:ptCount val="${categories.length}"/>${cats}</c:strLit></c:cat><c:val><c:numLit><c:formatCode>General</c:formatCode><c:ptCount val="${values.length}"/>${vals}</c:numLit></c:val></c:ser>`;
}

const AXES = `<c:catAx><c:axId val="111"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="b"/><c:numFmt formatCode="General" sourceLinked="0"/><c:tickLblPos val="nextTo"/><c:crossAx val="222"/><c:crosses val="autoZero"/></c:catAx><c:valAx><c:axId val="222"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="l"/><c:majorGridlines/><c:numFmt formatCode="General" sourceLinked="0"/><c:tickLblPos val="nextTo"/><c:crossAx val="111"/><c:crosses val="autoZero"/></c:valAx>`;

function chartXml(slide: number, kind: "bar" | "line"): string {
  const months = "Jan Feb Mar Apr May Jun Jul Aug Sep Oct Nov Dec".split(" ");
  const sers = Array.from({ length: kind === "bar" ? 3 : 2 }, (_, s) =>
    series(
      s,
      `Series ${s + 1}`,
      months,
      months.map((_, m) => ((slide * 17 + s * 29 + m * 11) % 90) + 10),
    ),
  ).join("");
  const plot =
    kind === "bar"
      ? `<c:barChart><c:barDir val="col"/><c:grouping val="clustered"/><c:varyColors val="0"/>${sers}<c:gapWidth val="150"/><c:axId val="111"/><c:axId val="222"/></c:barChart>`
      : `<c:lineChart><c:grouping val="standard"/><c:varyColors val="0"/>${sers}<c:marker val="1"/><c:axId val="111"/><c:axId val="222"/></c:lineChart>`;
  return (
    XML_DECL +
    `<c:chartSpace xmlns:c="${C_NS}" xmlns:a="${A_NS}" xmlns:r="${R_NS}"><c:chart><c:title><c:tx><c:rich><a:bodyPr/><a:p><a:r><a:t>${kind === "bar" ? "Revenue" : "Trend"} ${slide + 1}</a:t></a:r></a:p></c:rich></c:tx><c:overlay val="0"/></c:title><c:autoTitleDeleted val="0"/><c:plotArea><c:layout/>${plot}${AXES}</c:plotArea><c:legend><c:legendPos val="b"/><c:overlay val="0"/></c:legend><c:plotVisOnly val="1"/></c:chart></c:chartSpace>`
  );
}

async function shapesCharts(): Promise<Uint8Array> {
  const charts = new Map<string, string>();
  const slides = Array.from({ length: 40 }, (_, s): SlideSpec => {
    const shapes = Array.from({ length: 12 }, (_, i) =>
      shapeXml(
        10 + i,
        s + i,
        228600 + (i % 4) * 1371600,
        1371600 + Math.floor(i / 4) * 1005840,
      ),
    ).join("");
    const group = `<p:grpSp><p:nvGrpSpPr><p:cNvPr id="40" name="Group"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm rot="${(s % 4) * 300000}"><a:off x="228600" y="4572000"/><a:ext cx="5486400" cy="1828800"/><a:chOff x="0" y="0"/><a:chExt cx="5486400" cy="1828800"/></a:xfrm></p:grpSpPr>${Array.from(
      { length: 4 },
      (_, i) => shapeXml(41 + i, s + i + 5, i * 1371600, 0),
    ).join(
      "",
    )}${customShapeXml(46, 0, 914400)}${customShapeXml(47, 2743200, 914400)}</p:grpSp>`;
    charts.set(`ppt/charts/chart${s * 2 + 1}.xml`, chartXml(s, "bar"));
    charts.set(`ppt/charts/chart${s * 2 + 2}.xml`, chartXml(s, "line"));
    return {
      xml: slideXml(
        placeholder(
          2,
          "Title 1",
          '<p:ph type="title"/>',
          "",
          `<a:p>${run(`Metrics ${s + 1}`)}</a:p>`,
        ) +
          shapes +
          group +
          chartFrame(50, "rId2", xfrm(6035040, 1371600, 5852160, 2560320)) +
          chartFrame(51, "rId3", xfrm(6035040, 4023360, 5852160, 2468880)),
      ),
      rels: [
        {
          id: "rId2",
          type: "chart",
          target: `../charts/chart${s * 2 + 1}.xml`,
        },
        {
          id: "rId3",
          type: "chart",
          target: `../charts/chart${s * 2 + 2}.xml`,
        },
      ],
    };
  });
  return writePackage({ slides, charts });
}

const SLIDE_REL = `${REL}/slide`;
const SLIDE_TYPE =
  "application/vnd.openxmlformats-officedocument.presentationml.slide+xml";

// Same approach as scripts/bench-deck.ts, which grows a deck for the editor profile.
async function growDeck(source: string, count: number): Promise<Uint8Array> {
  const zip = await JSZip.loadAsync(readFileSync(source));
  const sourceSlides = Object.keys(zip.files)
    .filter((path) => /^ppt\/slides\/slide\d+\.xml$/.test(path))
    .sort((a, b) => Number(a.match(/\d+/)![0]) - Number(b.match(/\d+/)![0]));
  const slides = await Promise.all(
    sourceSlides.map(async (path) => ({
      xml: await zip.file(path)!.async("string"),
      rels:
        (await zip
          .file(path.replace("slides/", "slides/_rels/") + ".rels")
          ?.async("string")) ?? "",
    })),
  );
  for (const path of sourceSlides) {
    zip.remove(path);
    zip.remove(path.replace("slides/", "slides/_rels/") + ".rels");
  }

  const sldIds: string[] = [];
  const presentationRels: string[] = [];
  const overrides: string[] = [];
  for (let index = 0; index < count; index++) {
    const { xml, rels: slideRels } = slides[index % slides.length];
    const name = `slide${index + 1}.xml`;
    zip.file(`ppt/slides/${name}`, xml);
    zip.file(
      `ppt/slides/_rels/${name}.rels`,
      slideRels.replace(/<Relationship [^>]*notesSlide[^>]*\/>/g, ""),
    );
    sldIds.push(`<p:sldId id="${256 + index}" r:id="rIdBench${index}"/>`);
    presentationRels.push(
      `<Relationship Id="rIdBench${index}" Type="${SLIDE_REL}" Target="/ppt/slides/${name}"/>`,
    );
    overrides.push(
      `<Override PartName="/ppt/slides/${name}" ContentType="${SLIDE_TYPE}"/>`,
    );
  }

  const presentation = await zip.file("ppt/presentation.xml")!.async("string");
  zip.file(
    "ppt/presentation.xml",
    presentation.replace(
      /<p:sldIdLst>[\s\S]*?<\/p:sldIdLst>/,
      `<p:sldIdLst xmlns:r="${R_NS}">${sldIds.join("")}</p:sldIdLst>`,
    ),
  );
  const relsPath = "ppt/_rels/presentation.xml.rels";
  const presRels = (await zip.file(relsPath)!.async("string")).replace(
    /<Relationship [^>]*Type="[^"]*\/slide"[^>]*\/>/g,
    "",
  );
  zip.file(
    relsPath,
    presRels.replace(
      "</Relationships>",
      `${presentationRels.join("")}</Relationships>`,
    ),
  );
  const types = (
    await zip.file("[Content_Types].xml")!.async("string")
  ).replace(/<Override PartName="\/ppt\/slides\/slide\d+\.xml"[^>]*\/>/g, "");
  zip.file(
    "[Content_Types].xml",
    types.replace("</Types>", `${overrides.join("")}</Types>`),
  );
  return generate(zip);
}

export async function generateBenchDecks(): Promise<void> {
  mkdirSync(BENCH_DECKS_DIR, { recursive: true });
  const exported = join(FIXTURES, "adventure-club-pin-and-paper.pptx");
  const decks: Record<(typeof BENCH_DECKS)[number], () => Promise<Uint8Array>> =
    {
      small: async () => readFileSync(exported),
      "text-heavy": () =>
        writePackage({
          slides: Array.from({ length: 60 }, (_, i) => textHeavySlide(i)),
        }),
      "image-heavy": imageHeavy,
      "many-slides": () => growDeck(exported, 300),
      "shapes-charts": shapesCharts,
    };
  for (const name of BENCH_DECKS) {
    const bytes = await decks[name]();
    writeFileSync(join(BENCH_DECKS_DIR, `${name}.pptx`), bytes);
    console.log(`${name}.pptx: ${(bytes.byteLength / 1024).toFixed(0)} KiB`);
  }
}

if (import.meta.url === `file://${process.argv[1]}`) {
  await generateBenchDecks();
}

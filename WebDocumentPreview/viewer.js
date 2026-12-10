//const statusElement = document.getElementById('status');
//const previewElement = document.getElementById('preview');
console.log("viewer started");
//console.log("Viewer started");

console.log(
    "Mammoth.js読み込み確認:",
    typeof mammoth
);
console.log("JSZip", typeof JSZip);

const params = new URLSearchParams(window.location.search);
const fileUrl = params.get('url');

const status = document.getElementById('status');
const documentFrame = document.getElementById('documentFrame');
const pptxPreview = document.getElementById("pptxPreview");
const downloadButton = document.getElementById("downloadButton");
const xlsxPreview = document.getElementById("xlsxPreview");

let originalFile = null;
let originalFilename = "document";
// 
// document.body.appendChild(status);

const DRAWING_NS = 
    "http://schemas.openxmlformats.org/drawingml/2006/main";

const PRESENTATION_NS =
    "http://schemas.openxmlformats.org/presentationml/2006/main";

const REL_NS =
    "http://schemas.openxmlformats.org/package/2006/relationships";

const OFFICE_REL_NS = 
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

function parseXml(xml){
    const parser = new DOMParser();
    const result = parser.parseFromString(xml, "application/xml");

    if(result.querySelector("parsererror")){
        throw new Error("XML解析に失敗しました");
    }

    return result;
}

function resolvePath(baseDir, target){
    const url = new URL(
        target,
        "https://ppax.local/" + baseDir
    );

    return url.pathname.replace(/^\/+/, "");
}

async function getRelationships(zip, path, baseDir) {
    const file = zip.file(path);//現在ここ

    if(!file){
        return {};
    }

    const xml = await file.async("string");
    const doc = parseXml(xml);

    const relationships = {};

    const elements = doc.getElementsByTagNameNS(
        REL_NS,
        "Relationship"
    );

    for(const element of elements){
        const id = element.getAttribute("Id");
        const target = element.getAttribute("Target");
        const mode = element.getAttribute("TargetMode");

        if(mode === "External"){
            continue;
        }

        relationships[id] = resolvePath(baseDir, target);
    }

    return relationships;
}

function firstDescendendantNS(element, namespace, localName){
    return element.getElementsByTagNameNS(
        namespace,
        localName
    )[0] || null;
}

function getPlaceholderKey(shape){
    const placeholder = firstDescendendantNS(
        shape,
        PRESENTATION_NS,
        "ph"
    );

    if(!placeholder) return null;

    const type = placeholder.getAttribute("type") || "obj";
    const index = placeholder.getAttribute("idx") || "0";

    return `${type}:${index}`;
}

function getShapeTransform(shape){
    const shapeProperties = firstDescendendantNS(
        shape,
        PRESENTATION_NS,
        "spPr"
    ) || firstDescendendantNS(
        shape,
        PRESENTATION_NS,
        "grpSpPr"
    );

    if(!shapeProperties) return null;

    const transform = firstDescendendantNS(
        shapeProperties,
        DRAWING_NS,
        "xfrm"
    );

    if(!transform) return null;

    const offset = firstDescendendantNS(
        transform,
        DRAWING_NS,
        "off"
    );

    const extent = firstDescendendantNS(
        transform,
        DRAWING_NS,
        "ext"
    );

    if(!offset || !extent) return null;

    return {
        x: Number(offset.getAttribute("x") || 0),
        y: Number(offset.getAttribute("y") || 0),
        cx: Number(extent.getAttribute("cx") || 0),
        cy: Number(extent.getAttribute("cy") || 0)
    };
}

async function getLayoutPlaceholderTransforms(zip, slidePath){
    const slideName = slidePath.split("/").pop();

    const relPath =
    "ppt/slides/_rels/" + slideName + ".rels";

    const relationships = await getRelationships(
        zip,
        relPath,
        "ppt/slides/"
    );

    const layoutPath = Object.values(relationships).find(path =>
        path.includes("slideLayouts/")
    );

    if(!layoutPath || !zip.file(layoutPath)){
        return {};
    }

    const layoutXml = await zip.file(layoutPath).async("string");
    const layoutDoc = parseXml(layoutXml);

    const shapes = layoutDoc.getElementsByTagNameNS(
        PRESENTATION_NS,
        "sp"
    );

    const transforms = {};

    for(const shape of shapes){
        const key = getPlaceholderKey(shape);
        const shapeTransform = getShapeTransform(shape);

        if(key && shapeTransform){
            transforms[key] = shapeTransform;
        }
    }

    return transforms;
}

function getShapeText(shape){
    const textBody = firstDescendendantNS(
        shape,
        PRESENTATION_NS,
        "txBody"
    );

    if (!textBody) return "";

    const paragraphs = textBody.getElementsByTagNameNS(
        DRAWING_NS,
        "p"
    );

    const lines = [];

    for (const paragraph of paragraphs){
        const runs = paragraph.getElementsByTagNameNS(
            DRAWING_NS,
            "t"
        );

        let line = "";

        for (const run of runs){
            line += run.textContent || "";
        }

        lines.push(line);
    }

    return lines.join("\n").trim();
}

function getShapeFontSize(shape){
    const runProperties = shape.getElementsByTagNameNS(
        DRAWING_NS,
        "rPr"
    );

    if(runProperties.length > 0){
        const size = Number(
            runProperties[0].getAttribute("sz")
        );

        if(size > 0) return size / 100;
    }

    const endProperties = shape.getElementsByTagNameNS(
        DRAWING_NS,
        "endParaRPr"
    );

    if(endProperties.length > 0){
        const size = Number(
            endProperties[0].getAttribute("sz")
        );

        if(size > 0) return size / 100;
    }

    return 18;
}

function getShapeColor(shape){
    const solidFill = firstDescendendantNS(
        shape,
        DRAWING_NS,
        "srgbClr"
    );

    if(solidFill){
        const value = solidFill.getAttribute("val");

        if(/^[0-9a-f]{6}$/i.test(value)){
            return `#${value}`;
        }
    }

    return "#222";
}

async function getSlideObjects(zip, slidePath){
    const slideName = slidePath.split("/").pop();

    const relationships = await getRelationships(
        zip,
        `ppt/slides/_rels/${slideName}.rels`,
        "ppt/slides/"
    );

    const layoutTransforms = 
        await getLayoutPlaceholderTransforms(
            zip,
            slidePath
        );
    
    const slideXml = await zip.file(slidePath).async("string");
    const slideDoc = parseXml(slideXml);

    const shapeTree = firstDescendendantNS(
        slideDoc,
        PRESENTATION_NS,
        "spTree"
    );

    if(!shapeTree) return [];

    const objects = [];

    for(const node of Array.from(shapeTree.children)){
        const localName = node.localName;

        if(localName !== "sp"  && localName !== "pic"){
            continue;
        }

        let transform = getShapeTransform(node);

        if(!transform){
            const key = getPlaceholderKey(node);

            if(key){
                transform = layoutTransforms[key] || null;
            }
        }

        if(!transform || !transform.cx || !transform.cy){
            continue;
        }

        if(localName === "sp"){
            const text = getShapeText(node);

            if(!text) continue;

            objects.push({
                type: "text",
                ...transform,
                text,
                fontSize: getShapeFontSize(node),
                color: getShapeColor(node)
            });
        }

        if(localName === "pic"){
            const blip = firstDescendendantNS(
                node,
                DRAWING_NS,
                "blip"
            );

            if(!blip) continue;

            const relationshipId = blip.getAttributeNS(
                OFFICE_REL_NS,
                "embed"
            );

            const imagePath = relationships[relationshipId];

            if(!imagePath) continue;

            const imageFile = zip.file(imagePath);

            if(!imageFile) continue;

            const extension = imagePath
                .split(".")
                .pop()
                .toLowerCase();

            const mimeTypes = {
                png: "image/png",
                jpg: "image/jpeg",
                jpeg: "image/jpeg",
                gif: "image/gif",
                bmp: "image/bmp",
                webp: "image/webp",
                svg: "image/svg+xml"
            };

            const mime = mimeTypes[extension];

            if(!mime){
                console.warn(
                   "未対応の画像形式:",
                    extension,
                    imagePath  
                );

                continue;
            }

            const base64 = await imageFile.async("base64");

            objects.push({
                type: "image",
                ...transform,
                src: `data:${mime};base64,${base64}`
            });
        }
    }

    return objects;
}

// async function getSlideImages(zip, slidePath) {
//     const slideName = slidePath.split("/").pop();

//     const relPath =
//         "ppt/slides/_rels/" + slideName + ".rels";

//     const relationships = await getRelationships(
//         zip,
//         relPath,
//         "ppt/slides/"
//     );

//     const slideFile = await zip.file(slidePath).async("string");
//     const slidexml = parseXml(slideFile);

//     const pictures = slidexml.getElementsByTagNameNS(
//         PRESENTATION_NS,
//         "pic"
//     );

//     const images = [];

//     for(const picture of pictures){
//         const blips = picture.getElementsByTagNameNS(
//             DRAWING_NS,
//             "blip"
//         );

//         if(blips.length === 0){
//             continue;
//         }

//         const relationshipId = blips[0].getAttributeNS(
//             OFFICE_REL_NS,
//             "embed"
//         );

//         const imagePath = relationships[relationshipId];

//         if(!imagePath){
//             continue;
//         }

//         const imageFile = zip.file(imagePath);

//         if(!imageFile){
//             continue;
//         }

//         const extension = imagePath.split(".").pop().toLowerCase();

//         const mimeTypes = {
//             png: "image/png",
//             jpg: "image/jpeg",
//             jpeg: "image/jpeg",
//             gif: "image/gif",
//             bmp: "image/bmp",
//             webp: "image/webp"
//         };

//         const mime = mimeTypes[extension];

//         if(!mime){
//             continue;
//         }

//         const base64 = await imageFile.async("base64");

//         images.push(
//             `data:${mime};base64,${base64}`
//         );
//     }

//     return images;
// }

// async function getSlideText(zip, slidePath){
//     const xml = await zip.file(slidePath).async("string");
//     const doc = parseXml(xml);

//     const paragraphs = doc.getElementsByTagNameNS(
//         DRAWING_NS,
//         "p"
//     );

//     const texts = [];

//     for(const paragraph of paragraphs){
//         const textElements = paragraph.getElementsByTagNameNS(
//             DRAWING_NS,
//             "t"
//         );

//         let text = "";

//         for(const element of textElements){
//             text += element.textContent;
//         }

//         if(text.trim()){
//             texts.push(text);
//         }
//     }

//     return texts;
// }

async function convertPptx(arrayBuffer) {
    const zip = await JSZip.loadAsync(arrayBuffer);

    const presentationFile = zip.file(
        "ppt/presentation.xml"
    );
    
    if(!presentationFile){
        throw new Error(
            "Powerpointの構成ファイルが見つかりません"
        );
    }

    const presentationXml =
        await presentationFile.async("string");

    const presentationDoc = parseXml(presentationXml);

    const slideSize = firstDescendendantNS(
        presentationDoc,
        PRESENTATION_NS,
        "sldSz"
    );

    if(!slideSize){
        throw new Error(
            "スライドサイズが取得できません"
        );
    }

    const dimensions = {
        width: Number(slideSize.getAttribute("cx")),
        height: Number(slideSize.getAttribute("cy"))
    };

    const presentationRels = await getRelationships(
        zip,
        "ppt/_rels/presentation.xml.rels",
        "ppt/"
    );

    const slideIds = presentationDoc.getElementsByTagNameNS(
        PRESENTATION_NS,
        "sldId"
    );

    const slides = [];

    for(const slideId of slideIds){
        const relationshipId = slideId.getAttributeNS(
            OFFICE_REL_NS,
            "id"
        );

        const slidePath = presentationRels[relationshipId];

        if(!slidePath || !zip.file(slidePath)){
            continue;
        }

        const objects = await getSlideObjects(
            zip,
            slidePath
        );

        slides.push({
            objects
        });

    }

    return {
        slides,
        dimensions
    };
}

function displaySlides(slides, dimensions){
    documentFrame.hidden = true;
    pptxPreview.hidden = false;

    pptxPreview.replaceChildren();

    slides.forEach((slide, index) => {
        const slideElement = document.createElement("section");
        slideElement.className = "slide";

        const title = document.createElement("h2");
        title.textContent = `スライド ${index + 1}`;

        slideElement.appendChild(title);

        const canvas = document.createElement("div");
        canvas.className = "slide-canvas";

        canvas.style.aspectRatio = 
            `${dimensions.width} / ${dimensions.height}`;

        for(const object of slide.objects){
            const element = document.createElement(
                object.type === "image" ? "img" : "div"
            );

            element.classList.add("slide-object");

            element.style.left =
                `${object.x / dimensions.width * 100}%`;

            element.style.top =
                `${object.y / dimensions.height * 100}%`;

            element.style.width =
                `${object.cx / dimensions.width * 100}%`;

            element.style.height =
                `${object.cy / dimensions.height * 100}%`;

            if(object.type === "text"){
                element.classList.add("slide-text");

                element.textContent = object.text;

                element.style.color = object.color;
            } else{
                element.src = object.src;
                element.alt = "スライド内の画像";
            }

            canvas.appendChild(element);
            
        }

        slideElement.appendChild(canvas);
        pptxPreview.appendChild(slideElement);
        
    });
}

function applyXlsxCellStyle(td, cell, fontStyle, borderStyle){
    if(!cell) return;

    const style = cell.s;

    const fillColor =
        style.fgColor?.rgb ||
        style.fgColor?.argb;
    
    if(fillColor && style?.patternType === "solid"){
        td.style.backgroundColor =
            "#" + fillColor.slice(-6);
    }
    
    if(fillColor){
        td.style.backgroundColor =
            "#" + fillColor.slice(-6);
    }

    const fontColor =
        style.fill?.fgColor?.rgb ||
        style.fill?.fgColor?.argb;

    if (fontColor){
        td.style.color =
            "#" + fontColor.slice(-6);
    }

    if(fontStyle?.color){
        td.style.color = fontStyle.color;
    }

    if(fontStyle?.bold){
        td.style.fontWeight = "bold";
    }

    if(fontStyle?.italic){
        td.style.fontStyle = "italic";
    }

    if(fontStyle?.size){
        td.style.fontSize =
            `${fontStyle.size}pt`;
    }

    if(fontStyle?.underline){
        td.style.textDecoration = "underline";
    }

        // 罫線を適用
    if(borderStyle?.top){
        td.style.borderTop = borderStyle.top;
    }

    if(borderStyle?.bottom){
        td.style.borderBottom = borderStyle.bottom;
    }

    if(borderStyle?.left){
        td.style.borderLeft = borderStyle.left;
    }

    if(borderStyle?.right){
        td.style.borderRight = borderStyle.right;
    }

    if(style.alignment?.horizontal){
        td.style.textAlign =
            style.alignment.horizontal;
    }

    if(style.alignment?.vertical){
        const vertical = style.alignment.vertical;

        const verticalMap = {
            top: "top",
            center: "middle",
            bottom: "bottom"
        };

        td.style.verticalAlign =
            verticalMap[vertical] || "middle";
    }

    if(style.alignment?.wrapText){
        td.style.whiteSpace = "pre-wrap";
    }
}

async function getXlsxFontStyles(zip, workbook){

    const result = {};

    const MAIN_NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";

    console.log("Excel内部のファイル一覧:");

    Object.keys(zip.files).forEach(path => {
        console.log(path);
    });

    const stylesFile = zip.file("xl/styles.xml");

    if(!stylesFile){
        console.warn("styles.xmlが見つかりません");
        return result;
    }

    const stylesXml = await stylesFile.async("string");
    const stylesDoc = parseXml(stylesXml);

    const fontsElement = stylesDoc.getElementsByTagNameNS(
        MAIN_NS,
        "fonts"
    )[0];

    const fonts = [];

    if(fontsElement){
        const fontElements = fontsElement.getElementsByTagNameNS(
            MAIN_NS,
            "font"
        );

        for(const fontElement of fontElements){
            const getChild = (name) =>
                fontElement.getElementsByTagNameNS(
                    MAIN_NS,
                    name
                )[0];

            const boldElement = getChild("b");
            const italicElement = getChild("i");
            const underlineElement = getChild("u");
            const szElement = getChild("sz");
            const colorElement = getChild("color");

            let color = null;

            if(colorElement){
                const rgb = colorElement.getAttribute("rgb");

                if(rgb){
                    color = "#" + rgb.slice(-6);
                }
            }

            fonts.push({
                bold: !!boldElement &&
                    boldElement.getAttribute("val") !== "0",
                italic: !!italicElement &&
                    italicElement.getAttribute("val") !== "0",
                underline: !!underlineElement &&
                    underlineElement.getAttribute("val") !== "0",
                size: szElement
                    ? Number(szElement.getAttribute("val"))
                    : null,
                color
            });
        }
    }

    const cellXfsElement = stylesDoc.getElementsByTagNameNS(
        MAIN_NS,
        "cellXfs"
    )[0];

    const cellXfs = [];

    if(cellXfsElement){
        const xfElements = cellXfsElement.getElementsByTagNameNS(
            MAIN_NS,
            "xf"
        );

        for(const xf of xfElements){
            cellXfs.push(
                Number(xf.getAttribute("fontId") || 0)
            );
        }
    }

    const workbookFile = zip.file("xl/workbook.xml");
    const relsFile = zip.file("xl/_rels/workbook.xml.rels");
    
    if(!workbookFile || !relsFile){
        console.warn("workbook.xmlまたはそのリレーションが見つかりません");
        return result;
    }

    const workbookXml = await workbookFile.async("string");
    const workbookDoc = parseXml(workbookXml);

    const relationships = await getRelationships(
        zip,
        "xl/_rels/workbook.xml.rels",
        "xl/"
    );

    const sheetElements =
        workbookDoc.getElementsByTagNameNS(
            MAIN_NS,
            "sheet"
        );

    for(const sheetElement of sheetElements){

        const sheetName = sheetElement.getAttribute("name");

        const relationId =
            sheetElement.getAttributeNS(OFFICE_REL_NS, "id");

        const sheetPath = relationships[relationId];

        if(!sheetPath) continue;

        const sheetFile = zip.file(sheetPath);

        if(!sheetFile) continue;

        const sheetXml = await sheetFile.async("string");
        const sheetDoc = parseXml(sheetXml);

        const cellElements =
            sheetDoc.getElementsByTagNameNS(MAIN_NS, "c");

        const sheetStyles = {};

        for(const cellElement of cellElements){

            const address = cellElement.getAttribute("r");
            const styleIndex =
                Number(cellElement.getAttribute("s") || 0);

            const fontIndex = cellXfs[styleIndex] ?? 0;
            const font = fonts[fontIndex];

            if(font){
                sheetStyles[address] = font;
            }
        }

        result[sheetName] = sheetStyles;
    }

    return result;
}

async function getXlesBorderStyles(zip){
    const result = {};

    const MAIN_NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";

    const stylesFile = zip.file("xl/styles.xml");

    if(!stylesFile){
        console.warn("styles.xmlが見つかりません");
        return result;
    }

    const stylesXml = await stylesFile.async("string");
    const stylesDoc = parseXml(stylesXml);

    const bordersElement = stylesDoc.getElementsByTagNameNS(
        MAIN_NS,
        "borders"
    )[0];

    const borders = [];

    if(bordersElement){
        const borderElements = bordersElement.getElementsByTagNameNS(
            MAIN_NS,
            "border"
        );

        const sideNames = [
            "top",
            "bottom",
            "left",
            "right"
        ];

        const styleMap = {
            thin: ["1px", "solid"],
            medium: ["2px", "solid"],
            thick: ["3px", "solid"],
            dashed: ["1px", "dashed"],
            dotted: ["1px", "dotted"],
            double: ["3px", "double"],
            hair: ["1px", "solid"],
            dashDot: ["1px", "dashed"],
            dashDotDot: ["1px", "dashed"],
            mediumDashed: ["2px", "dashed"],
            mediumDashDot: ["2px", "dashed"],
            mediumDashDotDot: ["2px", "dashed"],
            slantDashDot: ["2px", "dashed"]
        };

        for(const borderELement of borderElements){
            const border = {};

            for(const sideName of sideNames){
                const sideElement = borderELement.getElementsByTagNameNS(
                    MAIN_NS,
                    sideName
                )[0];
                
                if(!sideElement) continue;

                const excelStyle = sideElement.getAttribute("style");

                if(!excelStyle || !styleMap[excelStyle]) continue;

                const [width, style] = styleMap[excelStyle];

                const colorElement =
                    sideElement.getElementsByTagNameNS(
                        MAIN_NS,
                        "color"
                    )[0];
                
                let color = "#000000";

                if(colorElement){
                    const rgb = colorElement.getAttribute("rgb");

                    if(rgb){
                        color = "#" + rgb.slice(-6);
                    }
                }

                border[sideName] = 
                    `${width} ${style} ${color}`;
            }

            borders.push(border);
        }
    }

    const cellXfsElement = stylesDoc.getElementsByTagNameNS(
        MAIN_NS,
        "cellXfs"
    )[0];

    const cellXfs = [];

    if(cellXfsElement){
        const xfElements = cellXfsElement.getElementsByTagNameNS(
            MAIN_NS,
            "xf"
        );

        for(const xf of xfElements){
            cellXfs.push(
                Number(xf.getAttribute("borderId") || 0)
            );
        }
    }

    const workbookFile = zip.file("xl/workbook.xml");

    if(!workbookFile){
        return result;
    }

    const workbookXml = await workbookFile.async("string");
    const workbookDoc = parseXml(workbookXml);

    const relationships = await getRelationships(
        zip,
        "xl/_rels/workbook.xml.rels",
        "xl/"
    );

    const sheetElements = 
        workbookDoc.getElementsByTagNameNS(
            MAIN_NS,
            "sheet"
        );
    
    for(const sheetElement of sheetElements){

        const sheetName = sheetElement.getAttribute("name");

        const relationId =
            sheetElement.getAttributeNS(OFFICE_REL_NS, "id");

        const sheetPath = relationships[relationId];

        if(!sheetPath) continue;

        const sheetFile = zip.file(sheetPath);

        if(!sheetFile) continue;

        const sheetXml = await sheetFile.async("string");
        const sheetDoc = parseXml(sheetXml);

        const cellElements = 
            sheetDoc.getElementsByTagNameNS(MAIN_NS, "c");

        const sheetBorders = {};

        for(const cellElement of cellElements){
            
            const address = cellElement.getAttribute("r");

            const styleIndex = 
                Number(cellElement.getAttribute("s") || 0);

            const borderIndex = cellXfs[styleIndex] ?? 0;

            const border = borders[borderIndex];

            if(border && Object.keys(border).length > 0){
                sheetBorders[address] = border;
            }
        }

        result[sheetName] = sheetBorders;
    }

    return result;
}


function displayXlsx(
    workbook,
    fontStylesBysheet = {},
    borderStylesBysheet = {}
){
    documentFrame.hidden = true;
    pptxPreview.hidden = true;
    xlsxPreview.hidden = false;

    xlsxPreview.replaceChildren();

    const tabs = document.createElement("div");
    tabs.className = "sheet-tabs";

    const sheetContent = document.createElement("div");

    function showSheet(sheetName, activeButton){
        const sheet = workbook.Sheets[sheetName];

        sheetContent.replaceChildren();

        const range = sheet["!ref"];

        if(!range){
            sheetContent.textContent = "このシートにはデータがありません.";
            return;
        }

        const decoded = XLSX.utils.decode_range(range);
        const colProps = sheet["!cols"] || [];
        const rowProps = sheet["!rows"] || [];

        const table = document.createElement("table");
        table.className = "sheet-table";

        const maxRow = Math.min(decoded.e.r, decoded.s.r + 299);
        const maxCols = Math.min(decoded.e.c, decoded.s.c + 49);

        const headerRow = document.createElement("tr");
        const corner = document.createElement("th");
        headerRow.appendChild(corner);

        for(let c = decoded.s.c; c <= maxCols; c++){
            const th = document.createElement("th");
            th.textContent = XLSX.utils.encode_col(c);

            const col = colProps[c];

            if(col && col.wpx){
                th.style.width = `${col.wpx}px`;
            } else if(col && col.wch){
                th.style.width = `${col.wch * 7 + 5}px`;
            }

            headerRow.appendChild(th);
        }

        table.appendChild(headerRow);

        for(let r = decoded.s.r; r <= maxRow; r++){
            const tr = document.createElement("tr");
            const row = rowProps[r];

            if(row && row.hpx){
                tr.style.height = `${row.hpx}px`;
            }

            const rowHeader = document.createElement("th");
            rowHeader.textContent = r + 1;
            tr.appendChild(rowHeader);

            for(let c = decoded.s.c; c <= maxCols; c++){
                const address = XLSX.utils.encode_cell({
                    r: r,
                    c: c
                });

                const cell = sheet[address];
                const td = document.createElement("td");
                const col = colProps[c];

                if(col && col.wpx){
                    td.style.width = `${col.wpx}px`;
                } else if(col && col.wch){
                    td.style.width = `${col.wch * 7 + 5}px`;
                }

                if(cell){
                    td.textContent =
                        cell.w !== undefined
                            ? cell.w
                            : cell.v ?? "";

                    const fontStyle = fontStylesBysheet[sheetName]?.[address];

                    const borderStyle = borderStylesBysheet[sheetName]?.[address];
                    
                    applyXlsxCellStyle(
                        td,
                        cell,
                        fontStyle,
                        borderStyle
                    );
                }

                tr.appendChild(td);
            }

            table.appendChild(tr);
        }

        sheetContent.appendChild(table);

        tabs.querySelectorAll(".sheet-tab").forEach(button => {
            button.classList.remove("active");
        });

        activeButton.classList.add("active");
    }

    workbook.SheetNames.forEach((sheetName, index) => {
        const button = document.createElement("button");

        button.className = "sheet-tab";
        button.textContent = sheetName;

        button.addEventListener("click", () => {
            showSheet(sheetName, button);
        });

        tabs.appendChild(button);

        if(index === 0){
            showSheet(sheetName, button);
        }
    });

    xlsxPreview.appendChild(tabs);
    xlsxPreview.appendChild(sheetContent);
}

async function loadFile(){
    try{
        if(!fileUrl){
            throw new Error('URLが指定されていません');
        }

        status.textContent = 'ファイルを取得しています...';

        const response = await fetch(fileUrl, {
            credentials: "include"
        });

        if(!response.ok){
            throw new Error('ファイルの取得に失敗しました: ' + response.status);
        }

        const contentType = (
            response.headers.get("content-type") || ""
        ).split(";")[0].trim().toLowerCase();
            

        const finalUrl = new URL(response.url);

        const filename = decodeURIComponent(finalUrl.pathname.split("/").pop());

        const lowerFilename = filename.toLowerCase();

        const isDocx =
            filename.toLowerCase().endsWith(".docx") ||
            contentType === 
            "application/vnd.openxmlformats-officedocument.wordprocessingml.document";

        const isDoc = 
            filename.toLowerCase().endsWith(".doc") || 
            contentType === "application/msword";

        const isPptx = 
            lowerFilename.endsWith(".pptx") ||
            contentType ===
            "application/vnd.openxmlformats-officedocument.presentationml.presentation";

        const isXlsx =
            lowerFilename.endsWith(".xlsx") ||
            contentType ===
            "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet";

        const isPdf =
            lowerFilename.endsWith(".pdf") ||
            contentType === "application/pdf";

        if(isPdf){
            throw new Error("PDFファイルはプレビュー対象外です.");
        }

        console.log("取得ファイル名:", filename);
        console.log("取得MIMEタイプ:", contentType);
        console.log("DOCX判定:", isDocx);
        console.log("DOC判定:", isDoc);
        console.log("PPTX:", isPptx);
        console.log("XLSX:", isXlsx);

        const arrayBuffer = await response.arrayBuffer();

        originalFile = new Blob([arrayBuffer], {
            type: contentType || "application/octet-stream"
        });

        originalFilename = filename;
        downloadButton.disabled = false;

        let html;

        if(isXlsx){
            if(typeof XLSX === "undefined"){
                throw new Error("SheetJSが読み込まれていません");
            }

            status.textContent = "Excelを解析しています...";

            const workbook = XLSX.read(arrayBuffer, {
                type: "array",
                cellStyles: true
            });

            const zip = await JSZip.loadAsync(arrayBuffer);

            const fontStyleBysheet = 
                await getXlsxFontStyles(zip, workbook);

            console.log("シートごとのフォントスタイル情報:", fontStyleBysheet);

            const borderStylesBysheet =
                await getXlesBorderStyles(zip);

            console.log(
                "シートごとの罫線情報:",
                borderStylesBysheet
            );

            const firstSheet = 
                workbook.Sheets[workbook.SheetNames[0]];
            
            const styledCells = Object.entries(firstSheet)
                .filter(([key, cell]) =>
                    !key.startsWith("!") &&
                    cell &&
                    cell.s);

            console.log("書式情報を持つセル:", styledCells);

            console.log("セルの書式サンプル:", styledCells.slice(0, 10));

            // 書式情報の詳細を確認
            console.log(
                "書式の詳細:",
                styledCells.slice(0, 10).map(([address, cell]) => ({
                    address: address,
                    style: cell.s,
                    fill: cell.s?.fill,
                    font: cell.s?.font,
                    alignment: cell.s?.alignment,
                    border: cell.s?.border
                }))
            );

            // cell.sの内部構造を確認
            const styleSamples = styledCells.slice(0, 10).map(
                ([address, cell]) => ({
                    address: address,
                    styleType: typeof cell.s,
                    styleValue: cell.s,
                    styleKeys:
                        typeof cell.s === "object"
                            ? Object.keys(cell.s)
                            : []
                })
            );

            console.log(
                "cell.sの内部構造:",
                JSON.stringify(styleSamples, null, 2)
            );

            if(workbook.SheetNames.length === 0){
                throw new Error("シートが見つかりません");
            }

            displayXlsx(
                workbook,
                fontStyleBysheet,
                borderStylesBysheet
            );

            status.textContent =
                `表示完了: ${filename} (${workbook.SheetNames.length}シート)`;

            return;
        }

        if(isPptx){
            if(typeof JSZip === "undefined"){
                throw new Error("JSZipが読まれていません");
            }

            status.textContent = "PowerPointを解析しています...";

            const pptxData = await convertPptx(arrayBuffer);

            const slides = pptxData.slides;

            if(slides.length === 0){
                throw new Error("slide is missing...");
            }

            displaySlides(
                slides,
                pptxData.dimensions
            );

            status.textContent =
                `表示完了: ${filename} (${slides.length}枚)`;

            return;

            
        } else if(isDocx){

            if(typeof mammoth === "undefined"){
                throw new Error("Mammoth.jsが読み込まれていません");
            }

            status.textContent = "DOCXを変換しています...";

            const result = await mammoth.convertToHtml({
                arrayBuffer: arrayBuffer
            });

            console.log("変換時の警告:", result.messages);

            html = result.value;

        } else if(isDoc){

            if(typeof docToText === "undefined"){
                throw new Error("JSDocが読み込まれていません");
            }

            status.textContent = "DOCを変換しています...";

            const text = docToText(arrayBuffer);

            if(text === null){
                throw new Error( "このDOCファイルは解析できませんでした。");
            }

            const escapedText = text
                .replace(/&/g, "&amp;")
                .replace(/</g, "&lt;")
                .replace(/>/g, "&gt;");

            html = `
                <div style="
                    white-space: pre-wrap;
                    font-family: sans-serif;
                    line-height: 1.8;
                    overflow-wrap: anywhere;
                ">${escapedText}</div>
            `;

        } else {

            throw new Error(
                 `未対応のファイル形式です。\nファイル名: ${filename}\n形式: ${contentType}`
            );
        }

        

        //console.log("変換時の警告:", result.messages);

        const previewHtml = `
            <!DOCTYPE html>
            <html lang="ja">
            <head>
                <meta charset="UTF-8">
                <style>
                    body {
                        max-width: 900px;
                        margin: 40px auto;
                        padding: 40px;
                        font-family: sans-serif;
                        line-height: 1.8;
                        color: #222;
                        background: white;
                    }

                    img {
                        max-width: 100%;
                        height: auto;
                    }

                    table {
                        border-collapse: collapse;
                        max-width: 100%;
                    }

                    td, th {
                        border: 1px solid #aaa;
                        padding: 8px;
                    }
                </style>
            </head>
            <body>
                ${html}
            </body>
            </html>
        `;

        pptxPreview.hidden = true;
        documentFrame.hidden = false;
        documentFrame.srcdoc = previewHtml;

        status.textContent =
            `表示完了: ${filename}`;

        // info.textContent = 
        //     `ファイルURL: ${response.url}\n` +
        //     `ファイル形式: ${blob.type || '不明'}\n` +
        //     `ファイルサイズ: ${blob.size} バイト\n`;

        // document.body.appendChild(info);

        // console.log("ファイル取得成功:", blob);
    }catch(error){

        console.error(error);
        status.textContent = 
            'エラー: ' + error.message;

        
    }
}

downloadButton.addEventListener("click", () => {
    if(!originalFile) return;

    const downloadUrl = URL.createObjectURL(originalFile);

    const link = document.createElement("a");
    link.href = downloadUrl;
    link.download = originalFilename;

    document.body.appendChild(link);
    link.click();
    link.remove();

    setTimeout(() => {
        URL.revokeObjectURL(downloadUrl);
    }, 1000);
});

loadFile();
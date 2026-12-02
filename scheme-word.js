"use strict";

(() => {
  const transitionalWord = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
  const strictWord = "http://purl.oclc.org/ooxml/wordprocessingml/main";
  const packageRelations = "http://schemas.openxmlformats.org/package/2006/relationships";
  const packageTypes = "http://schemas.openxmlformats.org/package/2006/content-types";
  const documentPart = "word/document.xml";
  const relationPart = "word/_rels/document.xml.rels";
  const typesPart = "[Content_Types].xml";
  const emuPerTwip = 635;
  const largeJpegBytes = 1024 * 1024;

  function parseXml(part, path) {
    if (!part) throw new Error("В шаблоне Word не найден служебный файл " + path + ".");
    const document = new DOMParser().parseFromString(part.asText(), "application/xml");
    if (document.getElementsByTagNameNS("*", "parsererror").length) {
      throw new Error("В шаблоне Word повреждён служебный файл " + path + ".");
    }
    return document;
  }

  function namespaces(word) {
    const strict = word === strictWord;
    const prefix = strict ? "http://purl.oclc.org/ooxml/" : "http://schemas.openxmlformats.org/";
    const landmark = strict ? "/" : "/2006/";
    return {
      w: word,
      wp: prefix + "drawingml" + landmark + "wordprocessingDrawing",
      a: prefix + "drawingml" + landmark + "main",
      pic: prefix + "drawingml" + landmark + "picture",
      r: prefix + "officeDocument" + landmark + "relationships"
    };
  }

  function documentFactory(document, spaces) {
    return function node(tag, attributes = {}, children = []) {
      const prefix = tag.slice(0, tag.indexOf(":"));
      const element = document.createElementNS(spaces[prefix], tag);
      for (const [name, value] of Object.entries(attributes)) {
        const separator = name.indexOf(":");
        if (separator === -1) element.setAttribute(name, value);
        else element.setAttributeNS(spaces[name.slice(0, separator)], name, value);
      }
      element.append(...children);
      return element;
    };
  }

  function addPackageElement(root, tag, attributes) {
    const element = root.ownerDocument.createElementNS(root.namespaceURI, tag);
    for (const [name, value] of Object.entries(attributes)) element.setAttribute(name, value);
    root.append(element);
  }

  function children(parent, namespace, name) {
    return Array.from(parent?.children ?? [])
      .filter(child => child.namespaceURI === namespace && child.localName === name);
  }

  function measure(element, namespace, attribute, fallback) {
    const value = element?.getAttributeNS(namespace, attribute);
    const match = value?.trim().match(/^(-?\d+(?:\.\d+)?)(mm|cm|in|pt|pc|pi)?$/i);
    if (!match) return fallback;
    const unit = { mm: 1440 / 25.4, cm: 1440 / 2.54, in: 1440, pt: 20, pc: 240, pi: 240 };
    const number = Number(match[1]) * (match[2] ? unit[match[2].toLowerCase()] : 1);
    return Number.isFinite(number) ? number : fallback;
  }

  function sectionSpace(section, word) {
    const size = children(section, word, "pgSz")[0];
    const margin = children(section, word, "pgMar")[0];
    const landscape = size?.getAttributeNS(word, "orient") === "landscape";
    const width = measure(size, word, "w", landscape ? 16838 : 11906);
    const height = measure(size, word, "h", landscape ? 11906 : 16838);
    const edge = name => Math.abs(measure(margin, word, name, 1440));
    const printableWidth = width - edge("left") - edge("right")
      - Math.max(0, measure(margin, word, "gutter", 0));
    const columns = children(section, word, "cols")[0];
    const columnWidths = children(columns, word, "col")
      .map(column => measure(column, word, "w", NaN)).filter(value => value > 0);
    const count = measure(columns, word, "num", columnWidths.length || 1);
    if (count > 1) {
      const gap = measure(columns, word, "space", 720);
      const equalWidth = (printableWidth - (count - 1) * gap) / count;
      return {
        width: columnWidths.length ? Math.min(printableWidth, ...columnWidths) : equalWidth,
        height: height - edge("top") - edge("bottom")
      };
    }
    return { width: printableWidth, height: height - edge("top") - edge("bottom") };
  }

  function imageSize(page, space, caption) {
    const charactersPerLine = Math.max(1, Math.floor(space.width / 150));
    const captionLines = Math.ceil(caption.length / charactersPerLine);
    // Leave room for the caption, paragraph spacing and the inline image baseline.
    const reserve = Math.max(850, captionLines * 320 + 400);
    const scale = emuPerTwip * Math.min(space.width / page.width, (space.height - reserve) / page.height);
    if (!(scale > 0)) throw new Error("В последнем разделе Word недостаточно места для схемы.");
    return { cx: Math.max(1, Math.floor(page.width * scale)), cy: Math.max(1, Math.floor(page.height * scale)) };
  }

  function paragraphProperties(node, caption) {
    return node("w:pPr", {}, [
      node("w:keepNext", { "w:val": Number(caption) }),
      node("w:keepLines", { "w:val": 1 }),
      node("w:pageBreakBefore", { "w:val": Number(caption) }),
      node("w:widowControl", { "w:val": 0 }),
      node("w:spacing", {
        "w:before": 0, "w:after": caption ? 120 : 0,
        "w:line": caption ? 320 : 240, "w:lineRule": caption ? "exact" : "auto"
      }),
      node("w:ind", { "w:left": 0, "w:right": 0, "w:firstLine": 0 }),
      node("w:jc", { "w:val": "center" })
    ]);
  }

  function captionParagraph(node, caption) {
    return node("w:p", {}, [
      paragraphProperties(node, true),
      node("w:r", {}, [
        node("w:rPr", {}, [
          node("w:b"),
          node("w:sz", { "w:val": 26 }),
          node("w:szCs", { "w:val": 26 })
        ]),
        node("w:t", {}, [caption])
      ])
    ]);
  }

  function pictureParagraph(node, pictureNamespace, size, relation, drawingId, pictureId, name, caption) {
    const picture = node("pic:pic", {}, [
      node("pic:nvPicPr", {}, [
        node("pic:cNvPr", { id: pictureId, name }),
        node("pic:cNvPicPr", {}, [node("a:picLocks", { noChangeAspect: 1 })])
      ]),
      node("pic:blipFill", {}, [
        node("a:blip", { "r:embed": relation }),
        node("a:stretch", {}, [node("a:fillRect")])
      ]),
      node("pic:spPr", {}, [
        node("a:xfrm", {}, [node("a:off", { x: 0, y: 0 }), node("a:ext", size)]),
        node("a:prstGeom", { prst: "rect" }, [node("a:avLst")])
      ])
    ]);
    const inline = node("wp:inline", { distT: 0, distB: 0, distL: 0, distR: 0 }, [
      node("wp:extent", size),
      node("wp:effectExtent", { l: 0, t: 0, r: 0, b: 0 }),
      node("wp:docPr", { id: drawingId, name, descr: caption }),
      node("wp:cNvGraphicFramePr", {}, [node("a:graphicFrameLocks", { noChangeAspect: 1 })]),
      node("a:graphic", {}, [node("a:graphicData", { uri: pictureNamespace }, [picture])])
    ]);
    return node("w:p", {}, [
      paragraphProperties(node, false),
      node("w:r", {}, [node("w:drawing", {}, [inline])])
    ]);
  }

  function drawingIds(zip, mainDocument) {
    const ids = new Set();
    for (const part of zip.file(/^word\/.*\.xml$/i)) {
      if (part.name !== documentPart && !/\b(?:docPr|cNvPr)\b/.test(part.asText())) continue;
      const xml = part.name === documentPart ? mainDocument : parseXml(part, part.name);
      for (const name of ["docPr", "cNvPr"]) {
        for (const drawing of xml.getElementsByTagNameNS("*", name)) {
          ids.add(Number(drawing.getAttribute("id")));
        }
      }
    }
    let id = 1;
    return () => {
      while (ids.has(id)) id += 1;
      return id++;
    };
  }

  function addMediaType(root, name, extension) {
    const mediaType = "image/" + extension;
    const registered = children(root, packageTypes, "Default")
      .find(entry => entry.getAttribute("Extension").toLowerCase() === extension);
    if (!registered) {
      addPackageElement(root, "Default", { Extension: extension, ContentType: mediaType });
    } else if (registered.getAttribute("ContentType") !== mediaType) {
      addPackageElement(root, "Override", { PartName: "/" + name, ContentType: mediaType });
    }
  }

  function pageData(page, index) {
    const dataURL = page?.data;
    const prefix = typeof dataURL === "string" && /^data:image\/(png|jpeg);base64,/i.exec(dataURL);
    const data = prefix ? dataURL.slice(prefix[0].length) : "";
    if (!prefix || data.length % 4 !== 0 || !/^[A-Za-z0-9+/]+={0,2}$/.test(data)
        || !Number.isSafeInteger(page.width) || page.width < 1
        || !Number.isSafeInteger(page.height) || page.height < 1) {
      throw new Error("Не удалось вставить лист схемы " + (index + 1) + ".");
    }
    const padding = Number(data.endsWith("=")) + Number(data.endsWith("=="));
    const byteLength = data.length * 3 / 4 - padding;
    return { width: page.width, height: page.height, extension: prefix[1].toLowerCase(), data, byteLength };
  }

  function appendSchemeToWord(zip, attachment, system) {
    if (!attachment?.pages?.length) return zip;
    const pages = attachment.pages.map(pageData);
    const document = parseXml(zip.file(documentPart), documentPart);
    const word = document.documentElement.namespaceURI;
    if (word !== transitionalWord && word !== strictWord) {
      throw new Error("Формат документа Word не поддерживается для вставки схемы.");
    }
    const body = children(document.documentElement, word, "body")[0];
    if (!body) throw new Error("В шаблоне Word отсутствует основная часть документа.");
    const section = children(body, word, "sectPr").at(-1) ?? null;
    const space = sectionSpace(section, word);
    const spaces = namespaces(word);
    const node = documentFactory(document, spaces);
    const contentTypes = parseXml(zip.file(typesPart), typesPart);
    const originalRelations = zip.file(relationPart);
    const relations = originalRelations ? parseXml(originalRelations, relationPart)
      : document.implementation.createDocument(packageRelations, "Relationships");

    const usedRelations = new Set(children(relations.documentElement, packageRelations, "Relationship")
      .map(relation => relation.getAttribute("Id")));
    const usedNames = new Set(Object.keys(zip.files).map(name => name.toLowerCase()));
    const nextDrawingId = drawingIds(zip, document);
    const systemName = String(system ?? "").replace(/[\x00-\x08\x0B\x0C\x0E-\x1F]/g, "")
      .replace(/\s+/g, " ").trim();
    const media = [];

    let relationIndex = 0;
    let mediaIndex = 0;
    for (const [index, page] of pages.entries()) {
      const caption = "Аксонометрическая схема" + (systemName ? " — " + systemName : "")
        + (pages.length > 1 ? " — лист " + (index + 1) + " из " + pages.length : "");
      const size = imageSize(page, space, caption);
      let relation;
      do { relation = "rIdVentilationScheme" + ++relationIndex; } while (usedRelations.has(relation));
      let name;
      let path;
      do {
        name = "ventilation-scheme-" + ++mediaIndex + "." + page.extension;
        path = "word/media/" + name;
      } while (usedNames.has(path.toLowerCase()));

      addMediaType(contentTypes.documentElement, path, page.extension);
      addPackageElement(relations.documentElement, "Relationship", {
        Id: relation, Type: spaces.r + "/image", Target: "media/" + name
      });
      body.insertBefore(captionParagraph(node, caption), section);
      body.insertBefore(pictureParagraph(node, spaces.pic, size, relation, nextDrawingId(), nextDrawingId(), name, caption), section);
      const options = { base64: true };
      if (page.extension === "jpeg" && page.byteLength > largeJpegBytes) {
        // Recompressing large scanned JPEGs costs CPU with little reduction in size.
        options.compression = "STORE";
      }
      media.push({ path, data: page.data, options });
    }

    const serializer = new XMLSerializer();
    for (const image of media) zip.file(image.path, image.data, image.options);
    zip.file(documentPart, serializer.serializeToString(document));
    zip.file(relationPart, serializer.serializeToString(relations));
    zip.file(typesPart, serializer.serializeToString(contentTypes));
    return zip;
  }

  globalThis.appendSchemeToWord = appendSchemeToWord;
})();

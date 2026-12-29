/* Word-processing markup adapter. Only word/document.xml changes on export. */
const Word = (() => {
  const W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
  const M = "http://schemas.openxmlformats.org/drawingml/2006/main";
  const R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
  const all = (node, n) => [...node.getElementsByTagNameNS(W, n)];
  const kids = (node, n) =>
    node ? [...node.children].filter((x) => x.namespaceURI === W && x.localName === n) : [];
  const child = (node, n) => kids(node, n)[0];
  const attr = (node, k = "val") => node?.getAttributeNS(W, k) || "";
  const textOf = (p) =>
    all(p, "t")
      .map((n) => n.textContent)
      .join("");
  function xml(data) {
    const doc = new DOMParser().parseFromString(decode(data), "application/xml");
    if (doc.getElementsByTagName("parsererror").length) throw Error("Invalid Word XML / 文档结构不完整");
    return doc;
  }
  const isHan = (s) => /\p{Script=Han}/u.test(s);
  const isEnglish = (s) => /[a-z]/i.test(s) && !isHan(s);
  function read(files) {
    const doc = xml(files.get("word/document.xml"));
    const body = all(doc, "body")[0];
    if (!body) throw Error("Use a standard Word document / 请使用标准 Word 文档");
    if (["ins", "del", "moveFrom", "moveTo"].some((name) => all(doc, name).length))
      throw Error("Resolve tracked changes on a copy first / 请在文档副本中先处理修订");
    const rels = files.get("word/_rels/document.xml.rels"),
      images = new Map();
    if (rels)
      for (const node of xml(rels).documentElement.children) {
        let path = (node.getAttribute("Target") || "").replace(/^\/word\//, "");
        if (node.getAttribute("TargetMode") === "External") continue;
        if (/^media\/[^/]+\.(png|jpeg|jpg|gif|webp)$/i.test(path) && files.has("word/" + path)) {
          const mime = path.split(".").pop().toLowerCase().replace(/^jpg$/, "jpeg");
          images.set(
            node.getAttribute("Id"),
            new Blob([files.get("word/" + path)], { type: "image/" + mime }),
          );
        }
      }
    const ps = all(body, "p");
    if (ps.length > 2600 || all(body, "tbl").length > 160)
      throw Error("Please use a shorter chapter / 请拆分为较短的章节");
    const index = new Map(ps.map((p, i) => [p, i]));
    const pairs = [],
      blocks = [],
      meta = new Map(),
      notices = new Set();
    let pending = null;
    const pair = (a, b, kind) => {
      pairs.push({ first: a.id, second: b.id, kind });
      pending = null;
    };
    function paragraph(p, inTable = false) {
      const s = textOf(p),
        pr = child(p, "pPr"),
        style = attr(child(pr, "pStyle")).toLowerCase();
      const blip = p.getElementsByTagNameNS(M, "blip")[0],
        img = blip?.getAttributeNS(R, "embed");
      const role = img
        ? "figure"
        : inTable
          ? "cell"
          : /^(title|标题)$/.test(style)
            ? "title"
            : /^(heading|标题)[ _]?[1-9]/.test(style)
              ? "heading"
              : /caption|题注/.test(style) || /^\s*(figure|fig\.|图|表|table)\s*\d+/i.test(s)
                ? "caption"
                : "normal";
      const r = child(p, "r"),
        fmt = child(r, "rPr");
      const simple =
        kids(p, "r").length === 1 &&
        child(r, "t") &&
        all(p, "t").length === 1 &&
        [...r.children].every((c) => ["rPr", "t"].includes(c.localName)) &&
        [...p.children].every((c) =>
          ["pPr", "r", "proofErr", "bookmarkStart", "bookmarkEnd"].includes(c.localName),
        );
      const row = {
        id: index.get(p),
        s,
        role,
        sourceSize: Number(attr(child(fmt, "sz")) || 22) / 2,
        editable: !!simple,
        asset: img || "",
        page: !!child(pr, "pageBreakBefore") || all(p, "br").some((b) => attr(b, "type") === "page"),
        align: attr(child(pr, "jc")),
      };
      if (!inTable && s.trim()) {
        if (pending && isHan(s)) pair(pending, row, role === "caption" ? "caption" : "body");
        pending = isEnglish(s) ? row : null;
      }
      if (img && !images.has(img)) notices.add("image");
      if (!img && all(p, "drawing").length) notices.add("drawing");
      if (all(p, "instrText").length || all(p, "fldSimple").length) notices.add("fields");
      meta.set(row.id, row);
      return row;
    }
    for (const node of body.children) {
      if (node.localName === "p") {
        const row = paragraph(node);
        blocks.push(row);
        if (row.role === "figure") pending = null;
      } else if (node.localName === "tbl") {
        pending = null;
        const rows = kids(node, "tr").map((tr, ri) =>
          kids(tr, "tc").map((cell) =>
            kids(cell, "p").map((p) => {
              let m = paragraph(p, true);
              m.header = ri === 0;
              return m;
            }),
          ),
        );
        for (const row of rows) {
          if (row.length >= 2) {
            const a = row.at(-2),
              b = row.at(-1);
            if (a.length === 1 && b.length === 1 && isEnglish(a[0].s) && isHan(b[0].s))
              pair(a[0], b[0], "cell");
          }
        }
        blocks.push({ role: "table", rows });
      } else if (node.localName !== "sectPr") notices.add("other");
    }
    if (!meta.size) throw Error("No body paragraphs / 没有可读取的正文");
    if (all(body, "tbl").length !== blocks.filter((b) => b.role === "table").length) notices.add("nested");
    return { files, doc, blocks, images, pairs, meta, notices: [...notices] };
  }
  const order = {
    pPr: "pStyle keepNext keepLines pageBreakBefore framePr widowControl numPr suppressLineNumbers pBdr shd tabs suppressAutoHyphens kinsoku wordWrap overflowPunct topLinePunct autoSpaceDE autoSpaceDN bidi adjustRightInd snapToGrid spacing ind contextualSpacing mirrorIndents suppressOverlap jc textDirection textAlignment textboxTightWrap outlineLvl divId cnfStyle rPr sectPr pPrChange",
    rPr: "rStyle rFonts b bCs i iCs caps smallCaps strike dstrike outline shadow emboss imprint noProof snapToGrid vanish webHidden color spacing w kern position sz szCs highlight u effect bdr shd fitText vertAlign rtl cs em lang eastAsianLayout specVanish oMath",
    trPr: "cnfStyle divId gridBefore gridAfter wBefore wAfter cantSplit trHeight tblHeader tblCellSpacing jc hidden ins del trPrChange",
    tcPr: "cnfStyle tcW gridSpan hMerge vMerge tcBorders shd noWrap tcMar textDirection tcFitText vAlign hideMark",
    tblPr:
      "tblStyle tblpPr tblOverlap bidiVisual tblStyleRowBandSize tblStyleColBandSize tblW jc tblCellSpacing tblInd tblBorders shd tblLayout tblCellMar tblLook tblCaption tblDescription",
  };
  function set(parent, name, attrs = {}) {
    let item = child(parent, name);
    if (!item) {
      item = parent.ownerDocument.createElementNS(W, "w:" + name);
      const sequence = order[parent.localName]?.split(" ");
      if (sequence && sequence.includes(name)) {
        const before = [...parent.children].find(
          (el) => sequence.indexOf(el.localName) > sequence.indexOf(name),
        );
        parent.insertBefore(item, before || null);
      } else if (["pPr", "rPr", "tcPr", "tblPr"].includes(name))
        parent.insertBefore(item, parent.firstChild);
      else if (name === "trPr") parent.insertBefore(item, child(parent, "tc") || null);
      else parent.appendChild(item);
    }
    for (const [k, v] of Object.entries(attrs)) item.setAttributeNS(W, "w:" + k, String(v));
    return item;
  }

  function style(doc, opts, edits) {
    const copy = doc.doc.cloneNode(true);
    const ps = all(copy, "p"),
      active = opts.profile === "compact";
    for (const [id, r] of doc.meta) {
      const p = ps[id],
        role = r.role;
      if (edits.has(id)) {
        if (!r.editable) throw Error("Protected formatting / 复杂段落请在 Word 内编辑");
        const tx = all(p, "t")[0],
          s = edits.get(id);
        if (/[\x00-\x08\x0b\x0c\x0e-\x1f]/.test(s)) throw Error("Invalid control character");
        tx.textContent = s;
        tx.setAttributeNS("http://www.w3.org/XML/1998/namespace", "xml:space", "preserve");
      }
      if (
        !(role === "cell"
          ? opts.tables
          : role === "caption" || role === "figure"
            ? opts.figures
            : opts.body)
      )
        continue;
      const title = role === "title",
        heading = role === "heading",
        cap = role === "caption",
        table = role === "cell",
        fig = role === "figure";
      const pr = set(p, "pPr");
      if (heading || title || fig || (cap && !isHan(r.s))) set(pr, "keepNext", { val: 1 });
      if (cap || fig || heading || title) set(pr, "keepLines", { val: 1 });
      set(pr, "widowControl", { val: 1 });
      if (fig || cap) set(pr, "jc", { val: "center" });
      const spacing = set(pr, "spacing", {
        before: heading ? (active ? 125 : 185) : table ? 55 : 0,
        after: table ? 55 : cap ? 55 : fig ? 50 : active ? 60 : 100,
        line: active ? 250 : 276,
        lineRule: "auto",
      });
      for (const k of ["afterLines", "beforeLines", "afterAutospacing", "beforeAutospacing"])
        spacing.removeAttributeNS(W, k);
      if (fig || !r.s.trim()) continue;
      const half = title ? 36 : heading ? 28 : table || cap ? 20 : active ? 21 : 23;
      for (const run of kids(p, "r")) {
        if (
          !child(run, "t") ||
          child(run, "fldChar") ||
          child(run, "instrText") ||
          child(child(run, "rPr"), "vertAlign")
        )
          continue;
        const props = set(run, "rPr");
        const font = set(props, "rFonts", {
          ascii: heading || title ? "Calibri" : "Times New Roman",
          hAnsi: heading || title ? "Calibri" : "Times New Roman",
          eastAsia: "Microsoft YaHei",
        });
        for (const name of ["asciiTheme", "hAnsiTheme", "eastAsiaTheme", "cstheme"])
          font.removeAttributeNS(W, name);
        set(props, "sz", { val: half });
        set(props, "szCs", { val: half });
        if (heading || title || r.header) set(props, "b", { val: 1 });
        if (heading || title || cap || r.header) {
          const color = set(props, "color", {
            val: r.header ? "FFFFFF" : cap ? "45556D" : heading ? "344785" : "1E2541",
          });
          ["themeColor", "themeShade", "themeTint"].forEach((k) => color.removeAttributeNS(W, k));
        }
      }
    }
    if (opts.tables) {
      for (const tbl of kids(all(copy, "body")[0], "tbl")) {
        const pr = set(tbl, "tblPr"),
          borders = set(pr, "tblBorders");
        for (const side of ["top", "left", "bottom", "right", "insideH", "insideV"])
          set(borders, side, { val: "single", sz: 4, color: "CDD5E3" });
        kids(tbl, "tr").forEach((row, i) => {
          const tr = set(row, "trPr");
          set(tr, "cantSplit", { val: 1 });
          if (i === 0) set(tr, "tblHeader", { val: 1 });
          for (const cell of kids(row, "tc")) {
            const tc = set(cell, "tcPr"),
              fill = i === 0 ? "354879" : i % 2 === 1 ? "F2F5FA" : "FFFFFF";
            const shd = set(tc, "shd", { val: "clear", color: "auto", fill });
            for (const k of ["themeFill", "themeFillTint", "themeFillShade"]) shd.removeAttributeNS(W, k);
            set(tc, "vAlign", { val: "center" });
          }
        });
      }
    }
    const xmlText = new XMLSerializer().serializeToString(copy);
    const output = new Map(doc.files);
    output.set("word/document.xml", new TextEncoder().encode(xmlText));
    return FolioTwin.pack(output);
  }
  return { read, style };
})();

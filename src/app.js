let current,
  issues = [],
  historyEdits = [],
  edits = new Map(),
  isSample = true,
  formatted = true;
let name = "",
  active = null,
  assets = new Map(),
  epoch = 0;
const config = () => ({
  profile: $("#profile").value,
  body: $("#body").checked,
  tables: $("#tables").checked,
  figures: $("#figures").checked,
});
const val = (id) => edits.get(id) ?? current.meta.get(id).s;
const issueName = (c) =>
  c.kind === "caption"
    ? t("Caption reference", "题注编号")
    : c.diffs.some((d) => d.kind === "tags")
      ? t("Placeholder", "变量名")
      : t("Number or unit", "数值或单位");
const label = (k) =>
  ({ body: t("Body", "正文"), cell: t("Table", "表格"), caption: t("Caption", "题注") })[k];
function inspect() {
  issues = current.pairs
    .map((p) => ({ ...p, diffs: FolioTwin.differences(val(p.first), val(p.second)) }))
    .filter((p) => p.diffs.length);
}
function renderPaper(jump = false) {
  const opts = config(),
    paper = $("#paper"),
    top = paper.scrollTop;
  const marked = new Set(issues.map((i) => i.second));
  const piece = (r) => {
    const styled =
      formatted &&
      (r.role === "cell"
        ? opts.tables
        : r.role === "figure" || r.role === "caption"
          ? opts.figures
          : opts.body);
    const value = formatted ? val(r.id) : r.s;
    const link = r.asset && assets.get(r.asset);
    const classes = [
      r.role,
      !styled ? "source" : "",
      marked.has(r.id) ? "flag" : "",
      opts.profile === "compact" && styled ? "compact" : "",
      "r-" + r.id,
    ].join(" ");
    const size = Math.max(1.7, Math.min(5, r.sourceSize * 0.197));
    const align = ["center", "right", "left"].includes(r.align) ? r.align : "left";
    return `<p data-row="${r.id}" class="${classes}" style="--s:${size}cqw;--a:${align}">${link ? '<img alt="' + t("Embedded figure", "内嵌插图") + '" src="' + link + '">' : ""}${esc(value)}${r.asset && !link ? t("[Figure preserved]", "[保留原始插图]") : ""}</p>`;
  };
  const content = current.blocks
    .map((b) => {
      if (b.role === "table")
        return `<table class="${formatted && opts.tables ? "" : "plain"}">${b.rows.map((row) => "<tr>" + row.map((cell) => "<td>" + cell.map(piece).join("") + "</td>").join("") + "</tr>").join("")}</table>`;
      return (b.page ? '</article><article class="sheet">' : "") + piece(b);
    })
    .join("");
  paper.innerHTML = '<article class="sheet">' + content + "</article>";
  paper.scrollTop = jump ? 0 : top;
  $("#new").setAttribute("aria-pressed", formatted);
  $("#old").setAttribute("aria-pressed", !formatted);
}
function render(jump = false) {
  translate();
  inspect();
  $("#filename").textContent = name;
  $("#filename").title = name;
  $("#profile").setAttribute("aria-label", t("Spacing profile", "版式"));
  $("#undo").disabled = !historyEdits.length;
  const total = current.pairs.length;
  $("#meter").textContent = t(
    `${total} pairs checked · ${issues.length} to review`,
    `检查了 ${total} 组英中对照，${issues.length} 组待复核`,
  );
  $("#fill").style.width = (total ? (100 * (total - issues.length)) / total : 0) + "%";
  $("#issues").innerHTML =
    issues
      .map((c, i) => {
        const details = c.diffs
          .map((d) => [d.a.join(", ") || "∅", d.b.join(", ") || "∅"].map(esc).join(" / "))
          .join("<br>");
        return `<button class="issue" data-item="${i}"><i>${i + 1}</i><span><b>${issueName(c)}</b><small>${details}</small></span><em>›</em></button>`;
      })
      .join("") ||
    `<p class="ok">${total ? t("Paired values agree. Review translation and layout in Word.", "已识别段落里的数值和变量一致。请在 Word 中复核译文和版式。") : t("No adjacent English and Chinese pairs found. Formatting is available.", "未找到相邻英中段落，仍可排版。")}</p>`;
  $("#warning").hidden = !current.notices.length;
  $("#warning").textContent = t(
    "Some fields, objects or nested tables are shown partially. Inspect the saved file in Word.",
    "含复杂对象、嵌套表格或域，预览可能不完整，请在 Word 中复查。",
  );
  renderPaper(jump);
}
function showIssue(i) {
  const c = issues[i];
  if (!c) return;
  active = c;
  formatted = true;
  renderPaper();
  const row = $(".r-" + c.second);
  if (row) {
    row.classList.add("active");
    $("#paper").scrollTop +=
      row.getBoundingClientRect().top -
      $("#paper").getBoundingClientRect().top -
      $("#paper").clientHeight * 0.42;
  }
  $("#editTitle").textContent = issueName(c) + " · " + label(c.kind);
  $("#enText").textContent = val(c.first);
  const editable = current.meta.get(c.second).editable;
  $("#zhText").setCustomValidity("");
  $("#zhText").value = val(c.second);
  $("#zhText").readOnly = !editable;
  $("#fix").hidden = !isSample || !editable;
  $("#save").hidden = !editable;
  $("#editForm p").textContent = editable
    ? t(
        "Confirm against the source before saving. Changes apply to the exported copy.",
        "请核对原始数据。修改只写入导出的副本。",
      )
    : t(
        "This paragraph has rich formatting. Edit it in Word to protect its structure.",
        "这段文字含复杂格式。请在 Word 内修改以保留原始结构。",
      );
  $("#edit").showModal();
}
function sampleCorrection() {
  const source = current.meta.get(active.second).s;
  $("#zhText").setCustomValidity("");
  $("#zhText").value = source
    .replace("80 mm", "60 mm")
    .replace("图 2", "图 1")
    .replace("{sensor_id}", "{probe_id}");
  $("#zhText").focus();
}
async function loadDoc(data, filename, sample) {
  const ticket = ++epoch;
  try {
    const doc = Word.read(await FolioTwin.unpack(data));
    if (ticket !== epoch) return;
    for (const url of assets.values()) URL.revokeObjectURL(url);
    assets = new Map([...doc.images].map(([id, blob]) => [id, URL.createObjectURL(blob)]));
    name = filename;
    current = doc;
    isSample = sample;
    formatted = true;
    edits.clear();
    historyEdits = [];
    $("#profile").value = "manual";
    for (const id of ["body", "tables", "figures"]) $("#" + id).checked = true;
    render(true);
  } catch (e) {
    notify(e.message, true);
  }
}
function sample() {
  return loadDoc(bytes("field-guide.docx"), "field-guide.docx", true);
}
function saveFile() {
  try {
    const output = Word.style(current, config(), edits);
    download(name.replace(/\.docx$/i, "") + "-formatted.docx", output, output.type);
    notify(
      issues.length
        ? t(`Saved with ${issues.length} pairs to review.`, `已保存。还有 ${issues.length} 组需要复核。`)
        : t("Saved. Check pagination in Word.", "已保存。请在 Word 中复查分页。"),
    );
  } catch (e) {
    notify(e.message, true);
  }
}
function report() {
  let rows = [
    zh
      ? ["序号", "位置", "英文", "原始中文", "当前中文", "状态", "英文差异项", "中文差异项"]
      : [
          "Pair",
          "Location",
          "English",
          "Original Chinese",
          "Current Chinese",
          "Status",
          "EN tokens",
          "ZH tokens",
        ],
  ];
  current.pairs.forEach((p, i) => {
    const issue = issues.find((c) => c.second === p.second);
    rows.push([
      i + 1,
      label(p.kind),
      val(p.first),
      current.meta.get(p.second).s,
      val(p.second),
      issue ? issueName(issue) : t("Matched", "相符"),
      ...["a", "b"].map((k) => issue?.diffs.flatMap((d) => d[k]).join(" | ") || ""),
    ]);
  });
  download("FolioTwin-review.csv", csv(rows), "text/csv;charset=utf-8");
}

bindButtons({
  open: () => $("#file").click(),
  reset: sample,
  lang: () => {
    zh = !zh;
    render();
  },
  old: () => {
    formatted = false;
    renderPaper();
  },
  new: () => {
    formatted = true;
    renderPaper();
  },
  download: saveFile,
  report,
  fix: sampleCorrection,
  cancel: () => $("#edit").close(),
  example: () => download("field-guide.docx", bytes("field-guide.docx")),
  undo: () => {
    if (historyEdits.length) {
      edits = historyEdits.pop();
      formatted = true;
      render();
    }
  },
});
$("#editForm").onsubmit = (e) => {
  e.preventDefault();
  const v = $("#zhText").value.trim().replace(/\r?\n/g, " ");
  if (!v) {
    $("#zhText").setCustomValidity(t("Text is required.", "请输入文字。"));
    $("#zhText").reportValidity();
    return;
  }
  if (!current.meta.get(active.second).editable) return;
  if (v !== val(active.second)) {
    historyEdits.push(new Map(edits));
    if (historyEdits.length > 60) historyEdits.shift();
    edits.set(active.second, v);
  }
  $("#edit").close();
  render();
};
$("#zhText").oninput = () => $("#zhText").setCustomValidity("");
$("#file").onchange = async (e) => {
  const file = e.target.files[0];
  if (!file) return;
  e.target.value = "";
  if (!file.name.toLowerCase().endsWith(".docx") || file.size > 18 * 1024 ** 2) {
    notify(t("Choose a DOCX up to 18 MB.", "请选择不超过 18 MB 的 DOCX。"), true);
    return;
  }
  try {
    await loadDoc(new Uint8Array(await file.arrayBuffer()), file.name, false);
  } catch (e) {
    notify(e.message, true);
  }
};
$("#paper").onclick = (e) => {
  const target = e.target.closest("[data-row].flag");
  if (target) showIssue(issues.findIndex((p) => p.second === +target.dataset.row));
};
$("#issues").onclick = (e) => {
  const el = e.target.closest("[data-item]");
  if (el) showIssue(Number(el.dataset.item));
};
for (const id of ["body", "tables", "figures", "profile"])
  $("#" + id).onchange = () => {
    formatted = true;
    renderPaper();
  };
logoIcon($(".brand svg"));
sample();

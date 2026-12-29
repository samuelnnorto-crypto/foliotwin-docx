import { readFileSync, writeFileSync } from "node:fs";
import { fileURLToPath } from "node:url";

const root = new URL("../", import.meta.url);
const file = (name) => fileURLToPath(new URL(name, root));
const read = (name) => readFileSync(file(name), "utf8").replace(/\r\n/g, "\n");
const template = read("src/index.html");
const examples = ["field-guide.docx"];
const data = Object.fromEntries(
  examples.map((name) => [name, readFileSync(file("examples/" + name)).toString("base64")]),
);
const js = [
  '"use strict";',
  "const EXAMPLES = " + JSON.stringify(data) + ";",
  ...["ui", "core", "word", "app"].map((k) => read("src/" + k + ".js")),
].join("\n");
const html = template
  .replace("<!--css-->", () => "<style>\n" + read("src/style.css") + "</style>")
  .replace("<!--js-->", () => "<script>\n" + js.replace(/<\/script/gi, "<\\/script") + "\n</script>");
if (!html.includes("const EXAMPLES") || !html.includes("<style>")) throw Error("Missing build markers");
if (process.argv.includes("--check")) {
  if (read("index.html") !== html) throw Error("Run npm run build to refresh index.html.");
  console.log("Build is reproducible.");
} else {
  writeFileSync(file("index.html"), html);
  console.log("index.html", Buffer.byteLength(html), "bytes");
}

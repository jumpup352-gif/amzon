import { execFileSync } from "child_process";
import fs from "fs";
import { pathToFileURL } from "url";

const base = "C:/Users/Me/Desktop/amzom/aiレヴュー分析/A型看板";
const html = `${base}/presentation.html`;
const pdf = `${base}/A型看板_プレゼン資料.pdf`;
const uri = pathToFileURL(html).href;
const candidates = [
  "C:/Program Files (x86)/Microsoft/Edge/Application/msedge.exe",
  "C:/Program Files/Microsoft/Edge/Application/msedge.exe",
];
const edge = candidates.find((p) => fs.existsSync(p));
if (!edge) throw new Error("Edge not found");
execFileSync(
  edge,
  ["--headless", "--disable-gpu", "--no-pdf-header-footer", `--print-to-pdf=${pdf}`, uri],
  { stdio: "inherit" }
);
console.log("PDF bytes:", fs.statSync(pdf).size);

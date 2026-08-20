import fs from "node:fs";
import path from "node:path";

const articlePath = process.argv[2];
if (!articlePath) {
  throw new Error("Usage: node validate_markdown_article.mjs <article.md>");
}

const absolutePath = path.resolve(articlePath);
const markdown = fs.readFileSync(absolutePath, "utf8");
const linkPattern = /!?\[[^\]]*\]\(([^)]+)\)/g;
const imagePattern = /!\[[^\]]*\]\(([^)]+)\)/g;
const links = [...markdown.matchAll(linkPattern)].map((match) => match[1]);
const images = [...markdown.matchAll(imagePattern)].map((match) => match[1]);
const localLinks = links.filter((href) => !/^(https?:|mailto:|#)/i.test(href));
const missingLocalLinks = localLinks.filter((href) =>
  !fs.existsSync(path.resolve(path.dirname(absolutePath), href)),
);
const unfinishedMarkers = [...markdown.matchAll(/\b(?:TODO|TBD|FIXME)\b|\[INSERT[^\]]*\]/gi)].map(
  (match) => match[0],
);

const result = {
  article: absolutePath,
  headings: (markdown.match(/^#{1,6}\s+/gm) ?? []).length,
  images: images.length,
  totalLinks: links.length,
  localLinks: localLinks.length,
  externalLinks: links.length - localLinks.length,
  missingLocalLinks,
  unfinishedMarkers,
  status: missingLocalLinks.length === 0 && unfinishedMarkers.length === 0 ? "PASS" : "FAIL",
};

console.log(JSON.stringify(result, null, 2));
if (result.status !== "PASS") process.exitCode = 1;

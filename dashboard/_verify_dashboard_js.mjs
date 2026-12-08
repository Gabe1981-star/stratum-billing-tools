import fs from "node:fs";

const htmlPath = process.argv[2];
const html = fs.readFileSync(htmlPath, "utf8");
const scripts = [...html.matchAll(/<script>([\s\S]*?)<\/script>/g)];

if (scripts.length < 2) {
  throw new Error(`Expected embedded library and application scripts; found ${scripts.length}`);
}

new Function(scripts.at(-1)[1]);
console.log(`Application JavaScript syntax OK; script blocks: ${scripts.length}`);

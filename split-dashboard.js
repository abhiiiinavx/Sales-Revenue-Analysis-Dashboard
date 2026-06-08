const fs = require("fs");
const path = require("path");

const root = path.resolve(__dirname, "..");
const htmlPath = path.join(root, "outputs", "sales-revenue-dashboard.html");
const cssPath = path.join(root, "outputs", "styles.css");
const jsPath = path.join(root, "outputs", "app.js");

let html = fs.readFileSync(htmlPath, "utf8");
const style = html.match(/  <style>\r?\n([\s\S]*?)\r?\n  <\/style>/);
const script = html.match(/  <script>\r?\n([\s\S]*?)\r?\n  <\/script>\r?\n<\/body>/);

if (!style || !script) {
  throw new Error("Could not find inline style/script blocks.");
}

fs.writeFileSync(cssPath, style[1].replace(/\r?\n/g, "\n") + "\n");
fs.writeFileSync(jsPath, script[1].replace(/\r?\n/g, "\n") + "\n");

html = html.replace(style[0], '  <link rel="stylesheet" href="styles.css">');
html = html.replace(script[0], '  <script src="app.js"></script>\n</body>');

fs.writeFileSync(htmlPath, html.replace(/\r?\n/g, "\n"));
console.log("Dashboard split into HTML, CSS, and JS files.");

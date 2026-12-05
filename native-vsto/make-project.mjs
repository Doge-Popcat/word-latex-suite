import fs from "node:fs";
import path from "node:path";

const template = "D:/VS community/product/Common7/IDE/ProjectTemplates/CSharp/Office/Addins/2052/VSTOWord15AddInV4";
const target = path.resolve("native-vsto/WordLatexVsto");
fs.mkdirSync(target, { recursive: true });
fs.mkdirSync(path.join(target, "Properties"), { recursive: true });

const guid = "{" + crypto.randomUUID().toUpperCase() + "}";
const map = {
  "$safeprojectname$": "WordLatexVsto",
  "$guid2$": guid,
  "$targetframeworkversion$": "4.8",
  "$clrversion$": "4.0.30319",
};

function replace(text) {
  let out = text;
  for (const [key, value] of Object.entries(map)) out = out.split(key).join(value);
  return out;
}

const files = [
  ["AssemblyInfo.cs", "Properties/AssemblyInfo.cs"],
  ["Resources.cs", "Properties/Resources.cs"],
  ["Resources.resx", "Properties/Resources.resx"],
  ["Settings.cs", "Properties/Settings.cs"],
  ["Settings.settings", "Properties/Settings.settings"],
  ["ThisAddIn.Designer.cs", "ThisAddIn.Designer.cs"],
  ["ThisAddIn.Designer.xml", "ThisAddIn.Designer.xml"],
  ["WordAddIn.csproj", "WordLatexVsto.csproj"],
];

for (const [from, to] of files) {
  const text = fs.readFileSync(path.join(template, from), "utf8");
  fs.writeFileSync(path.join(target, to), replace(text), "utf8");
}

console.log("project at", target, "guid", guid);

// Copies only the files the website needs into ./dist, ready to upload (Netlify Drop, Vercel, GitHub Pages).
// Run: npm run build
import { cp, mkdir, rm } from "node:fs/promises";

const files = ["index.html", "app.html", "app.js", "excel-report.js", "website.js", "styles.css", "logo.jpg", "supabase-config.js", "sw.js", "logo.ico", "day.html", "day.js"];
await rm("dist", { recursive: true, force: true });
await mkdir("dist");
for (const file of files) await cp(file, `dist/${file}`);
console.log(`dist/ ready with ${files.length} files: ${files.join(", ")}`);

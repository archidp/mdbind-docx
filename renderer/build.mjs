import { build } from "esbuild";
import { cp, mkdir } from "node:fs/promises";
import { fileURLToPath } from "node:url";

const output = new URL("../cam_editor/excalidraw_assets/", import.meta.url);
await mkdir(output, { recursive: true });
await build({
  entryPoints: [fileURLToPath(new URL("./renderer.js", import.meta.url))],
  outfile: fileURLToPath(new URL("renderer.js", output)),
  bundle: true,
  minify: true,
  format: "iife",
  conditions: ["production"],
});
await cp(new URL("./node_modules/@excalidraw/excalidraw/dist/prod/fonts/", import.meta.url),
         new URL("fonts/", output), { recursive: true });
await cp(new URL("./licenses/", import.meta.url), new URL("licenses/", output), { recursive: true });

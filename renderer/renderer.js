import { exportToCanvas, restore } from "@excalidraw/excalidraw";

(async () => {
  const output = document.getElementById("result");
  try {
    const raw = atob(document.getElementById("drawing").textContent);
    const source = JSON.parse(new TextDecoder().decode(Uint8Array.from(raw, char => char.charCodeAt(0))));
    if (!Array.isArray(source.elements)) throw new Error("Il file non contiene una scena Excalidraw.");
    const drawing = restore(source, null, null);
    const canvas = await exportToCanvas({
      elements: drawing.elements,
      appState: { ...drawing.appState, exportBackground: true, exportWithDarkMode: false },
      files: drawing.files,
      maxWidthOrHeight: 2000,
    });
    output.textContent = canvas.toDataURL("image/png");
  } catch (error) {
    output.textContent = String(error.message || error);
  }
})();

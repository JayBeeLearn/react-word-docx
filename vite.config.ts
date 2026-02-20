import { defineConfig } from "vite";
import react from "@vitejs/plugin-react";

export default defineConfig({
  plugins: [react()],
  // Point the dev server root at the project root so index.html is found.
  root: ".",
  // When the example imports from "../src/DocxEngine", Vite resolves it
  // through the normal TS path — no alias needed.
});

import { StrictMode } from "react";
import { createRoot } from "react-dom/client";
import App from "@/App";
import {
  applyThemeClass,
  applyVisualTheme,
  readStoredTheme,
  readStoredVisualTheme,
} from "@/store/useAppStore";
import "@/index.css";

// Apply stored Light/Dark theme and visual theme before first paint to prevent flash
applyThemeClass(readStoredTheme());
applyVisualTheme(readStoredVisualTheme());

createRoot(document.getElementById("root")!).render(
  <StrictMode>
    <App />
  </StrictMode>
);

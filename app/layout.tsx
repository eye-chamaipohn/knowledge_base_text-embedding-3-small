import type { Metadata } from "next";
import "./globals.css";

export const metadata: Metadata = {
  title: "Local Knowledge Frontend",
  description: "Knowledge base builder and chat client for local knowledge workflows.",
};

const themeScript = `
(() => {
  try {
    const storedTheme = localStorage.getItem("lk.theme");
    const prefersDark = window.matchMedia("(prefers-color-scheme: dark)").matches;
    const theme = storedTheme === "dark" || storedTheme === "light" ? storedTheme : prefersDark ? "dark" : "light";
    document.documentElement.dataset.theme = theme;
  } catch {
    document.documentElement.dataset.theme = "light";
  }
})();
`;

export default function RootLayout({
  children,
}: Readonly<{
  children: React.ReactNode;
}>) {
  return (
    <html lang="en">
      <head>
        <script dangerouslySetInnerHTML={{ __html: themeScript }} />
      </head>
      <body>{children}</body>
    </html>
  );
}

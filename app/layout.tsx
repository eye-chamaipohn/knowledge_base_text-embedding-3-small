import type { Metadata } from "next";
import "./globals.css";

export const metadata: Metadata = {
  title: "Local Knowledge Frontend",
  description: "Knowledge base builder and chat client for local knowledge workflows.",
};

export default function RootLayout({
  children,
}: Readonly<{
  children: React.ReactNode;
}>) {
  return (
    <html lang="en">
      <body>{children}</body>
    </html>
  );
}

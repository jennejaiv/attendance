import type { Metadata } from "next";
import "./globals.css";

export const metadata: Metadata = {
  title: "Shift Hours Calculator",
  description: "Calculate credited duty hours and late minutes from an attendance workbook."
};

export default function RootLayout({ children }: Readonly<{ children: React.ReactNode }>) {
  return <html lang="en"><body>{children}</body></html>;
}
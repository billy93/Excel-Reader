import type { Metadata } from "next";
import { Geist, Geist_Mono } from "next/font/google";
import "./globals.css";
import { Toaster } from "@/components/ui/toaster";

const geistSans = Geist({
  variable: "--font-geist-sans",
  subsets: ["latin"],
});

const geistMono = Geist_Mono({
  variable: "--font-geist-mono",
  subsets: ["latin"],
});

export const metadata: Metadata = {
  title: "Excel Reader",
  description: "Upload file Excel untuk mengekstrak data",
  keywords: ["Excel", "Reader", "NIK", "Status"],
  authors: [{ name: "Andreas Billy" }],
  openGraph: {
    title: "Excel Reader",
    description: "Upload file Excel untuk mengekstrak data",
    url: "https://excel.andreasbilly.com",
    siteName: "Excel Reader",
    type: "website",
  },
  twitter: {
    card: "summary_large_image",
    title: "Excel Reader",
    description: "Upload file Excel untuk mengekstrak data",
  },
};

export default function RootLayout({
  children,
}: Readonly<{
  children: React.ReactNode;
}>) {
  return (
    <html lang="en" suppressHydrationWarning>
      <body
        className={`${geistSans.variable} ${geistMono.variable} antialiased bg-background text-foreground`}
      >
        {children}
        <Toaster />
      </body>
    </html>
  );
}

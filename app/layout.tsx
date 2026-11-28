export const metadata = { title: "ReelAxis Microsoft 365 MCP" };

export default function RootLayout({ children }: { children: React.ReactNode }) {
  return (
    <html lang="en">
      <body style={{ fontFamily: "system-ui, sans-serif", maxWidth: 640, margin: "10vh auto", padding: "0 16px", lineHeight: 1.5 }}>{children}</body>
    </html>
  );
}

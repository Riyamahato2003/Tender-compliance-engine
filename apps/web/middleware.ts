import { NextResponse, type NextRequest } from "next/server";

// This branch is a public browser-only portfolio demonstration. Never expose
// the original private pipeline, server actions, or analysis endpoints.
const publicPaths = new Set(["/", "/pdf.worker.min.mjs", "/tce-mark.svg", "/favicon.ico"]);

export function middleware(request: NextRequest) {
  const path = request.nextUrl.pathname;
  if ((request.method === "GET" || request.method === "HEAD") &&
      (publicPaths.has(path) || path.startsWith("/fonts/"))) {
    return NextResponse.next();
  }
  return new NextResponse("Not available in the public portfolio preview.", {
    status: 403, headers: { "Cache-Control": "no-store" },
  });
}

export const config = {
  matcher: ["/((?!_next/static|_next/image).*)"],
};

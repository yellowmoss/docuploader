const CORS_HEADERS = {
  "Access-Control-Allow-Origin": "*", // Replace "*" with your site origin in production
  "Access-Control-Allow-Methods": "POST, OPTIONS",
  "Access-Control-Allow-Headers": "Content-Type",
};

export default async function handler(req) {
  // Handle browser CORS preflight
  if (req.method === "OPTIONS") {
    return new Response(null, { status: 204, headers: CORS_HEADERS });
  }

  if (req.method !== "POST") {
    return Response.json(
      { ok: false, message: "Method not allowed. Use POST." },
      { status: 405, headers: CORS_HEADERS }
    );
  }

  try {
    // Parse multipart/form-data to verify receipt without saving anything
    const formData = await req.formData();
    const received = [];

    for (const [fieldName, value] of formData.entries()) {
      if (value && typeof value === "object" && "arrayBuffer" in value) {
        received.push({
          field: fieldName,
          filename: value.name || "unnamed",
          type: value.type || "application/octet-stream",
          size: value.size,
        });
      }
    }

    return Response.json(
      {
        ok: true,
        message: "upload successful",
        receivedCount: received.length,
      },
      { status: 200, headers: CORS_HEADERS }
    );
  } catch (err) {
    return Response.json(
      { ok: false, message: `Invalid upload payload: ${err.message}` },
      { status: 400, headers: CORS_HEADERS }
    );
  }
}

export const config = {
  path: "/api/upload-test",
};

const CORS_HEADERS = {
  "Access-Control-Allow-Origin": "*", // Replace "*" with your site origin in production
  "Access-Control-Allow-Methods": "POST, OPTIONS",
  "Access-Control-Allow-Headers": "Content-Type",
};

export default {
  async fetch(request) {
    // Handle browser CORS preflight
    if (request.method === "OPTIONS") {
      return new Response(null, { status: 204, headers: CORS_HEADERS });
    }

    if (request.method !== "POST") {
      return Response.json(
        { ok: false, message: "Method not allowed. Use POST." },
        { status: 405, headers: CORS_HEADERS }
      );
    }

    try {
      // Parse multipart/form-data to verify receipt without saving anything
      const formData = await request.formData();
      let fileCount = 0;

      for (const [, value] of formData.entries()) {
        if (value && typeof value === "object" && "arrayBuffer" in value) {
          fileCount += 1;
        }
      }

      return Response.json(
        {
          ok: true,
          message: "upload successful",
          receivedCount: fileCount,
        },
        { status: 200, headers: CORS_HEADERS }
      );
    } catch (err) {
      return Response.json(
        { ok: false, message: `Invalid upload payload: ${err.message}` },
        { status: 400, headers: CORS_HEADERS }
      );
    }
  },
};

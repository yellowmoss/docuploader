Cloudflare Worker

Place this in your Worker entry file 
(e.g., src/index.js). 

It uses standard ES module syntax, 
reads await request.formData(), and 
returns { ok: true, message: "upload successful" }:

Netlify Serverless Function

Place this file at 

netlify/functions/upload-test.mjs 

(which exposes /api/upload-test via config.path). 

It reads await req.formData() and returns a JSON response with "upload successful":

# AFD all states generator

An earlier attempt at one generator covering every state, rather than one app per state. Read `../DOC-GENERATOR-NOTES.md` for the shared rules.

Node and Express, using the `docx` library to build documents and `archiver` to package them. Note that this predates the master document and XML surgery approach that MO-AFD-Generator now uses, so wording here is built up in code rather than inherited from an approved master. Treat MO-AFD-Generator as the current reference implementation.

## Run it
```
npm install
node server.js
```

## What lives where
- `server.js` the web server
- `generateDocs.js` document generation
- `index.html` the input form

## Deploy
Railway project "AFD ALL STATES" (`afc989f5-e71a-4642-a83f-62eeb4e42fa6`). Push to `main` to deploy.

## Status
Last touched June 2026. Confirm with Marisa whether this is still live before investing in it, since the per state generators have moved well past it.

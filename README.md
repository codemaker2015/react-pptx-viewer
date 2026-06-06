# react-pptx-viewer

A small React + Vite starter that previews PowerPoint (.pptx) slides in the browser.

![demo](demo/demo.gif)

**Highlights**
- Lightweight Vite + React setup
- HMR during development
- Simple demo for rendering or navigating PPTX slides

## Quickstart

Install dependencies:

```bash
npm install
```

Run the development server:

```bash
npm run dev
```

Build for production:

```bash
npm run build
```

Preview the production build locally:

```bash
npm run preview
```

## Project structure

- `src/` — React source files and assets
- `public/` — static files served as-is
- `index.html` — Vite entry

## Usage

Open the app in your browser (usually at `http://localhost:5173`) after running the dev server. The demo UI lets you load and navigate `.pptx` files included in `public/` or uploaded at runtime.

If you want to integrate this viewer into another project, import the viewer component from `src/` and provide a PPTX file URL or file blob.

## Contributing

Contributions welcome — open an issue or submit a PR. Keep changes small and focused.

## License

MIT

import { defineConfig } from 'vite';

// Library build: one ESM file per public entry. The three runtime
// dependencies stay external, so an application bundles them once.
export default defineConfig({
  build: {
    target: 'es2022',
    sourcemap: false,
    minify: false,
    lib: {
      formats: ['es'],
      entry: {
        index: 'src/index.ts',
        docx: 'src/docx/index.ts',
        pptx: 'src/pptx/index.ts',
        html: 'src/html/index.ts',
        guides: 'src/guides/index.ts',
        markdown: 'src/guides/markdown.ts',
        slides: 'src/guides/slides.ts',
        layout: 'src/layout/index.ts',
        'pdf-preview': 'src/layout/pdfSource.ts',
        'pdf-attachments': 'src/layout/pdfAttachmentsEntry.ts',
        'pdf-form': 'src/pdf-form/index.ts',
        template: 'src/template/index.ts',
        recipe: 'src/recipe/index.ts',
        diagrams: 'src/diagrams/index.ts',
        'diagrams-d3': 'src/diagrams/d3.ts',
        ream: 'src/ream/index.ts',
        xlsx: 'src/xlsx/index.ts',
        'word-review': 'src/word-review/index.ts',
      },
    },
    rollupOptions: { external: ['docx', 'fflate', 'fast-xml-parser', 'd3-scale', 'd3-hierarchy', 'd3-shape', 'pptxgenjs'] },
  },
});

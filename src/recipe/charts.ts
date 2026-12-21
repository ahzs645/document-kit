import type { DiagramRegistry } from '../diagrams'
import type { ImageData } from '../model'
import { RecipeError } from './errors'
import { renderRecipe, type RenderOptions, type RenderResult } from './render'
import type { CompiledRecipe } from './types'

/**
 * Evaluate tags, filters, code components and loops exactly once. Each requested
 * chart receives its own image object in the resulting document. Fill these in
 * order so a long report never needs all of its raster surfaces at once.
 */
export async function renderRecipeWithCharts(
  compiled: CompiledRecipe,
  data: unknown,
  diagrams: Pick<DiagramRegistry, 'image'>,
  options: Omit<RenderOptions, 'chartImage'> = {},
): Promise<RenderResult> {
  const pending: { target: ImageData; source: unknown; width: number; path: string }[] = []
  const result = renderRecipe(compiled, data, {
    ...options,
    chartImage(source, width, path) {
      const target = { bytes: new Uint8Array(0) }
      pending.push({ target, source, width, path })
      return target
    },
  })
  for (const { target, source, width, path } of pending) {
    try {
      Object.assign(target, await diagrams.image({ renderer: 'graph-kit', source }, width))
    } catch (error) {
      throw new RecipeError('bad-value', error instanceof Error ? error.message : String(error), path)
    }
  }
  return result
}

/** IIFE entry for pages this repo did not bundle (the Electron runner injects it). */
import { runLayoutProbe } from './layout-probe'

;(window as unknown as { __dtoLayoutProbe: typeof runLayoutProbe }).__dtoLayoutProbe =
  runLayoutProbe

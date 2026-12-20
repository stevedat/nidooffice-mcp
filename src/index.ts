export { createNidoOfficeMcpServer, serveStdio, buildServerInstructions } from './server.js'
export { startHttpServer, type HttpServerHandle, type HttpServerOptions } from './transport/http.js'
export { FileStore, mimeTypeForPath, sanitizeFilename } from './transport/file-store.js'
export { CATALOG_TOOLS, buildZodShape, compileCliInvocation, type CatalogToolDef } from './tools/catalog.js'
export { DECK_TOOLS, runDeckToolSafe, type DeckToolDef } from './tools/deck.js'
export { SPACE_TOOLS, runSpaceTool, type SpaceToolDef } from './tools/space.js'
export {
  PREVIEW_APP_URI,
  PREVIEW_APP_MIME,
  PREVIEW_UI_TOOLS,
  buildPreviewStructuredContent,
} from './ui/preview-app.js'
export { GUIDE_RESOURCES, lookupEmbeddedGuide, type GuideResource } from './guides/embedded.js'
export { locateNidoOfficeCli, type CliDiscovery } from './engine/locator.js'
export { createExecutionContext, disposeExecutionContext, dispatchTool } from './engine/dispatcher.js'
export { executeStandaloneTool, STANDALONE_SUPPORTED_TOOLS } from './engine/standalone.js'
export {
  assertExpectedRevision,
  assertPathAllowed,
  assertSafeRemoteUrl,
  computeFileRevision,
  detectSpaceRole,
  isBlockedIp,
  PathBoundaryError,
  RevisionConflictError,
  SpaceWriteProtectedError,
  SsrfBlockedError,
} from './security.js'
export {
  SERVER_NAME,
  SERVER_VERSION,
  EXIT_CODES,
  type EngineMode,
  type ExecutionContext,
  type JsonError,
  type JsonOk,
  type ServerOptions,
  type ToolOutcome,
  type TransportMode,
} from './types.js'

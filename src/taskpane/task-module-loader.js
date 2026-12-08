import { loadLazyModule } from '../lib/lazy-module-loader.js';
import { canReadWordVisuals } from './word-visual-availability.js';

// Retry imports, never the native actions exported by those modules.
export const loadAgentActions = (options) => loadLazyModule('agent-actions',
    () => import(/* webpackChunkName: "agent-actions" */ './agent-actions.js'), { label: 'table and image tools', ...options });
export const loadDocumentEditActions = (options) => loadLazyModule('document-edit-actions',
    () => import(/* webpackChunkName: "document-edit-actions" */ './document-edit-actions.js'), { label: 'document editing tools', ...options });
export const loadFormatPlanning = (options) => loadLazyModule('visual-format',
    () => import(/* webpackChunkName: "visual-format" */ './format-planning-session.js'), { label: 'formatting tools', ...options });
export const loadFormatActions = (options) => loadLazyModule('format-actions',
    () => import(/* webpackChunkName: "format-actions" */ './word-format-actions.js'), { label: 'native formatting tools', ...options });
export const loadPageLayoutActions = (options) => loadLazyModule('page-layout-actions',
    () => import(/* webpackChunkName: "page-layout-actions" */ './page-layout-actions.js'), { label: 'native page layout tools', ...options });
export const loadHeaderFooterActions = (options) => loadLazyModule('header-footer-actions',
    () => import(/* webpackChunkName: "header-footer-actions" */ './header-footer-actions.js'), { label: 'native header and footer tools', ...options });
export const loadFormatProposalStage = (options) => loadLazyModule('format-proposals',
    () => import(/* webpackChunkName: "format-proposals" */ './format-proposal-stage.js'), { label: 'format and layout proposals', ...options });
export const loadTaskPlanner = (options) => loadLazyModule('task-planner',
    () => import(/* webpackChunkName: "task-planner" */ '../lib/task-planner.js'), { label: 'task planner', ...options });
export const loadTaskGraph = (options) => loadLazyModule('task-graph',
    () => import(/* webpackChunkName: "task-planner" */ '../lib/task-runtime/task-graph.js'), { label: 'task execution tools', ...options });
export const loadFileQuestion = (options) => loadLazyModule('file-question',
    () => import(/* webpackChunkName: "file-question" */ '../lib/file-question.js'), { label: 'reference reading tools', ...options });
export const loadMcpRuntime = (options) => loadLazyModule('mcp-runtime',
    () => import(/* webpackChunkName: "mcp-runtime" */ '../lib/mcp-runtime.js'), { label: 'MCP tools', ...options });
export const loadChunkProcessor = (options) => loadLazyModule('chunk-processor',
    () => import(/* webpackChunkName: "chunk-processor" */ '../lib/orchestrator.js'), { label: 'document processing tools', ...options });
export const loadDocumentChunker = (options) => loadLazyModule('document-chunker',
    () => import(/* webpackChunkName: "chunk-processor" */ '../lib/document-chunker.js'), { label: 'document chunking tools', ...options });
export const loadTableCreation = (options) => loadLazyModule('table-creation',
    () => import(/* webpackChunkName: "table-creation" */ './table-creation.js'), { label: 'table creation tools', ...options });
export const loadTablePatch = (options) => loadLazyModule('table-patch',
    () => import(/* webpackChunkName: "table-patch" */ '../lib/table-patch.js'), { label: 'table editing tools', ...options });
export const loadEditScope = (options) => loadLazyModule('edit-scope',
    () => import(/* webpackChunkName: "edit-scope" */ '../lib/edit-scope.js'), { label: 'edit scope guard', ...options });
export const loadCommentActions = (options) => loadLazyModule('comment-actions',
    () => import(/* webpackChunkName: "comment-actions" */ './comment-actions.js'), { label: 'comment tools', ...options });
export const loadImageClient = (options) => loadLazyModule('image-client',
    () => import(/* webpackChunkName: "image-client" */ '../lib/image-client.js'), { label: 'image generation client', ...options });
export const loadDocumentGenerator = (options) => loadLazyModule('document-generator',
    () => import(/* webpackChunkName: "document-generator" */ '../lib/document-generator.js'), { label: 'summary document generator', ...options });

/** Check the whole plan's required code before reading Word or calling task models. */
export async function preloadTaskModules(tasks, options = {}) {
    const types = new Set(tasks.map((task) => task.type));
    const loads = [loadTaskGraph(options)];
    if (types.has('table_management') || types.has('image_management')) loads.push(loadAgentActions(options));
    if (types.has('document_edit')) loads.push(loadDocumentEditActions(options));
    if (types.has('format') || types.has('insert')) {
        loads.push(loadFormatActions(options));
        if (options.visualFormatting ?? canReadWordVisuals()) loads.push(loadFormatPlanning(options));
    }
    if (types.has('comment_management')) loads.push(loadCommentActions(options));
    if (types.has('page_layout')) loads.push(loadPageLayoutActions(options));
    if (types.has('header_footer')) loads.push(loadHeaderFooterActions(options));
    if (types.has('header_footer') || types.has('page_layout') || types.has('format') || types.has('insert')) loads.push(loadFormatProposalStage(options));
    await Promise.all(loads);
}

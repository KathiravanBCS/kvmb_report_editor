/*
 * The page materialization layer.
 *
 * One implementation, shared by both exports: PDF and Word consume the same
 * MaterializedPage[] rather than each deriving pages of their own.
 */
export {
    MaterializationError,
    PAGE_CLASS,
    PAGE_NUMBER_ATTR,
    materializePages,
} from './pageMaterializer';
export type {
    MaterializeArgs,
    MaterializeResult,
    MaterializedPage,
    UnsupportedItem,
} from './pageMaterializer';

export { verifyMaterialization } from './verifyMaterialization';
export type {
    MaterializationIssue,
    MaterializationReport,
    VerifyArgs,
} from './verifyMaterialization';

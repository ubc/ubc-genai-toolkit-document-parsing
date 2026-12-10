/**
 * Loads the BUILT package (dist/) with Node's own require. End-to-end tests use it because the parser
 * loads its ESM-only dependencies with a dynamic import, which Node supports natively but not inside
 * the test runner's module sandbox. It also means these tests exercise exactly what apps run.
 * `npm test` builds first (see the "pretest" script).
 */
import { createRequire } from 'module';
import type * as Package from '../../src';

const nativeRequire = createRequire(__filename);
const pkg = nativeRequire('../../dist') as typeof Package;

export const { DocumentParsingModule, ParsingError, DocumentLimitError, DEFAULT_DOCUMENT_PARSING_LIMITS } = pkg;

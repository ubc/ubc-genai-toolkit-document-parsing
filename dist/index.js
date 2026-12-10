"use strict";
// Main entry point for the Document Parsing module
Object.defineProperty(exports, "__esModule", { value: true });
exports.DocumentLimitError = exports.UnsupportedFileTypeError = exports.ParsingError = exports.DEFAULT_DOCUMENT_PARSING_LIMITS = exports.DocumentParsingModule = void 0;
// Export the main facade class
var document_parsing_module_1 = require("./document-parsing-module");
Object.defineProperty(exports, "DocumentParsingModule", { enumerable: true, get: function () { return document_parsing_module_1.DocumentParsingModule; } });
// Default size limits (see DocumentParsingConfig.limits)
var limits_1 = require("./limits");
Object.defineProperty(exports, "DEFAULT_DOCUMENT_PARSING_LIMITS", { enumerable: true, get: function () { return limits_1.DEFAULT_DOCUMENT_PARSING_LIMITS; } });
// Export custom error types
var error_1 = require("./error");
Object.defineProperty(exports, "ParsingError", { enumerable: true, get: function () { return error_1.ParsingError; } });
Object.defineProperty(exports, "UnsupportedFileTypeError", { enumerable: true, get: function () { return error_1.UnsupportedFileTypeError; } });
Object.defineProperty(exports, "DocumentLimitError", { enumerable: true, get: function () { return error_1.DocumentLimitError; } });
//# sourceMappingURL=index.js.map
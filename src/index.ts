// Main entry point for the Document Parsing module

// Export the main facade class
export { DocumentParsingModule } from './document-parsing-module';

// Export configuration and result types
export {
	DocumentParsingConfig,
	ParseInput,
	ParsingResult,
	SupportedInputMimeType,
	SupportedInputExtension,
	SupportedOutputFormat,
	EmbeddedImage,
	ImageDescriber,
	ParsedSlide,
	SlideCallback,
	DocumentParsingLimits,
} from './types';

// Default size limits (see DocumentParsingConfig.limits)
export { DEFAULT_DOCUMENT_PARSING_LIMITS } from './limits';

// Export custom error types
export { ParsingError, UnsupportedFileTypeError, DocumentLimitError } from './error';
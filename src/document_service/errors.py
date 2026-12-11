from typing import NamedTuple


class ErrorDetail(NamedTuple):
    status: int
    message: str
    retryable: bool = False


ERRORS = {
    "INVALID_REQUEST": ErrorDetail(400, "Provide exactly one file and valid query options."),
    "UNAUTHORIZED": ErrorDetail(401, "A valid Bearer token is required."),
    "UPLOAD_TIMEOUT": ErrorDetail(408, "File upload timed out.", True),
    "INPUT_LIMIT_EXCEEDED": ErrorDetail(413, "The uploaded or expanded document exceeds the input limit."),
    "UNSUPPORTED_FORMAT": ErrorDetail(415, "This route does not support the file's actual format."),
    "DOCUMENT_CORRUPT": ErrorDetail(422, "The file is damaged or could not be parsed."),
    "DOCUMENT_ENCRYPTED": ErrorDetail(422, "The file is encrypted."),
    "DOCUMENT_NO_USABLE_CONTENT": ErrorDetail(422, "The file has no usable content."),
    "DOCUMENT_TEXT_ENCODING_UNSUPPORTED": ErrorDetail(422, "The text encoding could not be decoded."),
    "PDF_NO_TEXT_LAYER": ErrorDetail(422, "No extractable text was found in the PDF."),
    "DOCUMENT_CONVERSION_FAILED": ErrorDetail(422, "The document could not be converted to PDF."),
    "RESULT_LIMIT_EXCEEDED": ErrorDetail(422, "The result exceeds the configured output limit."),
    "CALLER_BUSY": ErrorDetail(429, "This caller already has an unfinished request.", True),
    "INTERNAL_ERROR": ErrorDetail(500, "An internal processing error occurred."),
    "SERVICE_BUSY": ErrorDetail(503, "No processing capacity is available.", True),
    "SERVICE_UNAVAILABLE": ErrorDetail(503, "A processing dependency is unavailable.", True),
    "CONVERSION_ENGINE_FAILED": ErrorDetail(
        503, "The conversion engine failed to produce a usable PDF.", True
    ),
    "DOCUMENT_PROCESSING_TIMEOUT": ErrorDetail(504, "The document processing deadline expired.", True),
}


class ServiceError(Exception):
    def __init__(self, code: str, *, diagnostic: str | None = None):
        self.code = code
        self.detail = ERRORS[code]
        self.diagnostic = diagnostic
        super().__init__(self.detail.message)

class WorkflowError(RuntimeError):
    """Base error for an expected workflow failure."""


class InputValidationError(WorkflowError):
    """Input data does not satisfy the registered contract."""


class TemplateMismatchError(WorkflowError):
    """A template does not match its registered identity or structure."""


class NotAWorkbookError(TemplateMismatchError):
    """The file cannot be read as an Excel workbook at all (docx zip,
    corrupt file, ...), so it cannot be identified as any role."""


class WorkflowBlockedError(WorkflowError):
    """A mandatory workflow gate has not been approved."""


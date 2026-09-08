class WorkflowError(RuntimeError):
    """Base error for an expected workflow failure."""


class InputValidationError(WorkflowError):
    """Input data does not satisfy the registered contract."""


class TemplateMismatchError(WorkflowError):
    """A template does not match its registered identity or structure."""


class WorkflowBlockedError(WorkflowError):
    """A mandatory workflow gate has not been approved."""


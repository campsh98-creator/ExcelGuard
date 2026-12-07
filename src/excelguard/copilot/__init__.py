"""ExcelGuard v0.2 Local Excel Copilot subpackage."""

from excelguard.copilot.document_loader import (
    SUPPORTED_INSTRUCTION_EXTENSIONS,
    DocumentLoadError,
    LoadedDocument,
    load_instruction_document,
)
from excelguard.copilot.engine import execute_copilot_plan
from excelguard.copilot.local_llm import (
    LocalLLMStatus,
    detect_local_llm,
    interpret_with_local_llm,
)
from excelguard.copilot.models import (
    Ambiguity,
    AmbiguitySeverity,
    ColumnProfile,
    CopilotRunResult,
    ExecutionPlan,
    OperationSpec,
    OperationType,
    SheetProfile,
    WorkbookProfile,
)
from excelguard.copilot.parser import parse_instructions, validate_plan
from excelguard.copilot.profiler import profile_workbook, read_sheet_table, resolve_column_name
from excelguard.copilot.validator import validate_copilot_output
from excelguard.copilot.workflows import (
    BUILTIN_TEMPLATES,
    SavedWorkflow,
    WorkflowMeta,
    list_workflows,
    load_workflow,
    rebind_workflow_to_workbooks,
    save_workflow,
)

__all__ = [
    "BUILTIN_TEMPLATES",
    "SUPPORTED_INSTRUCTION_EXTENSIONS",
    "Ambiguity",
    "AmbiguitySeverity",
    "ColumnProfile",
    "CopilotRunResult",
    "DocumentLoadError",
    "ExecutionPlan",
    "LoadedDocument",
    "LocalLLMStatus",
    "OperationSpec",
    "OperationType",
    "SavedWorkflow",
    "SheetProfile",
    "WorkbookProfile",
    "WorkflowMeta",
    "detect_local_llm",
    "execute_copilot_plan",
    "interpret_with_local_llm",
    "list_workflows",
    "load_instruction_document",
    "load_workflow",
    "parse_instructions",
    "profile_workbook",
    "read_sheet_table",
    "rebind_workflow_to_workbooks",
    "resolve_column_name",
    "save_workflow",
    "validate_copilot_output",
    "validate_plan",
]

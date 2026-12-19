from .humanizador import humanizar_documento_completo
from .motor_docx import DocxSurgeon, MotorDocx
from .motor_pptx import MotorPptx, PptxSurgeon
from .motor_xlsx import CirujanoXlsx, ExcelSurgeon, MotorXlsx, XlsxSurgeon
from .plantillas_apa import TEMPLATE_CATALOG
from .utilidades import NS, get_logger

__all__ = [
    "NS",
    "TEMPLATE_CATALOG",
    "MotorDocx",
    "MotorPptx",
    "MotorXlsx",
    "DocxSurgeon",
    "PptxSurgeon",
    "XlsxSurgeon",
    "CirujanoXlsx",
    "ExcelSurgeon",
    "get_logger",
    "humanizar_documento_completo",
]
__version__ = "1.1.0"

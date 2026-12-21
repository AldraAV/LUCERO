from .humanizador import humanizar_documento_completo
from .motor_docx import MotorDocx
from .motor_pptx import MotorPptx
from .motor_xlsx import MotorXlsx
from .plantillas_apa import CATALOGO_PLANTILLAS
from .utilidades import NS, obtener_registro

__all__ = [
    "NS",
    "CATALOGO_PLANTILLAS",
    "MotorDocx",
    "MotorPptx",
    "MotorXlsx",
    "obtener_registro",
    "humanizar_documento_completo",
]
__version__ = "1.1.0"

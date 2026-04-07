from dataclasses import dataclass
from typing import List, Optional

# Definición de datos (Pydantic/Data classes)

@dataclass
class Tecnico:
    codigo: int
    nombre_del_tecnico: str
    nombre_del_proyecto: str
    unidad: str

@dataclass
class ReportRequest:
    tech_id: str
    year: str
    months: List[str]
    images: List[str]
    img_descs: List[str]

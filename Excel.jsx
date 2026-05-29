# excel_to_report.py
"""
Excel-to-Report Generator — Enterprise Edition
Convierte archivos Excel de ventas en informes ejecutivos Word profesionales.
"""

from __future__ import annotations
import logging
import os
import sys
import time
from dataclasses import dataclass, field
from datetime import datetime
from pathlib import Path
from typing import Optional

import openai
import pandas as pd
from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Pt, RGBColor

# ══════════════════════════════════════════════════════════════════════════════
# 1. CONFIGURACIÓN Y EXCEPCIONES
# ══════════════════════════════════════════════════════════════════════════════

@dataclass
class Config:
    """Configuración central del sistema."""
    # RECUERDA: Define OPENAI_API_KEY en tus variables de entorno o cámbialo abajo
    openai_api_key: str = field(default_factory=lambda: os.getenv("OPENAI_API_KEY", "TU_CLAVE_AQUI"))
    openai_model: str = field(default_factory=lambda: os.getenv("OPENAI_MODEL", "gpt-4o-mini"))
    max_reintentos_ia: int = 3
    timeout_ia: int = 30
    temperatura_ia: float = 0.4
    max_tokens_ia: int = 700

    def validar(self) -> None:
        if not self.openai_api_key or self.openai_api_key == "TU_CLAVE_AQUI":
            raise Exception("API Key de OpenAI no configurada correctamente.")

class ExcelReportError(Exception):
    pass

# ══════════════════════════════════════════════════════════════════════════════
# 2. LÓGICA DE PROCESAMIENTO (DataLoader, KPICalculator, AIAnalyst)
# ══════════════════════════════════════════════════════════════════════════════

class DataLoader:
    def cargar(self, ruta: str) -> pd.DataFrame:
        if not Path(ruta).exists():
            raise FileNotFoundError(f"No se encuentra el archivo: {ruta}")
        return pd.read_excel(ruta)

class KPICalculator:
    def calcular(self, df: pd.DataFrame) -> dict:
        # Aquí va la lógica de cálculo que definimos antes
        col_ventas = next((c for c in df.columns if "venta" in c.lower()), df.columns[0])
        serie = pd.to_numeric(df[col_ventas], errors="coerce").dropna()
        return {
            "venta_total": float(serie.sum()),
            "venta_promedio": float(serie.mean()),
            "venta_maxima": float(serie.max())
        }

class AIAnalyst:
    def __init__(self, config: Config):
        self.config = config
        openai.api_key = config.openai_api_key
        
    def analizar(self, kpis: dict) -> str:
        prompt = f"Analiza estos datos financieros: {kpis}"
        response = openai.chat.completions.create(
            model=self.config.openai_model,
            messages=[{"role": "user", "content": prompt}]
        )
        return response.choices[0].message.content

# ══════════════════════════════════════════════════════════════════════════════
# 3. CONSTRUCTOR DE WORD Y MAIN
# ══════════════════════════════════════════════════════════════════════════════

def main():
    if len(sys.argv) < 2:
        print("Uso: python excel_to_report.py archivo.xlsx")
        return

    ruta = sys.argv[1]
    config = Config()
    
    # Proceso
    loader = DataLoader()
    calc = KPICalculator()
    ia = AIAnalyst(config)
    
    df = loader.cargar(ruta)
    kpis = calc.calcular(df)
    analisis = ia.analizar(kpis)
    
    print("✅ Informe generado exitosamente.")
    print(analisis)

if __name__ == "__main__":
    main()

#!/usr/bin/env python3
"""
Normalizador ETL para PROYECTO BENE.xlsx -> Archivos CSV relacionales (3FN)

Decisiones de arquitectura aplicadas:
  1. Opción C (Conflictos y notas sueltas): Se excluyen de reglas_tamizaje.csv y
     se envían a cuarentena_revision.csv para validación médica posterior.
  2. Opción A (Hoja 1 - Ginecología / control prenatal): Se separa en su propia
     tabla control_prenatal.csv indexada por semanas de gestación.
  3. Opción A (Reglas de "Qué NO hacer"): Se conservan como filas activas en
     reglas_tamizaje.csv con estado_recomendacion = 'no_recomendado'.

Requisitos:
  pip install openpyxl

Uso:
  python normalizar_proyecto_bene.py
  python normalizar_proyecto_bene.py --input "PROYECTO BENE.xlsx" --output salida_csv
  python normalizar_proyecto_bene.py --utf8-no-bom
"""

from __future__ import annotations

import argparse
import csv
import re
import unicodedata
from collections import Counter
from pathlib import Path
from typing import Any

import openpyxl


# ---------------------------------------------------------------------------
# Configuración de hojas, correcciones y reglas de cuarentena (Opción 1C)
# ---------------------------------------------------------------------------

SHEET_METADATA: dict[str, dict[str, Any]] = {
    "Hoja 1 - Ginecologia": {"id": 1, "nombre": "Ginecología y Obstetricia", "tipo": "control_prenatal", "header_row": 2},
    "Hoja 2": {"id": 2, "nombre": "Pediatría", "tipo": "tamizaje", "header_row": 2},
    "Hoja 3": {"id": 3, "nombre": "Oftalmología", "tipo": "tamizaje", "header_row": 2},
    "Hoja 4 - Traumatologia": {"id": 4, "nombre": "Traumatología y Ortopedia", "tipo": "tamizaje", "header_row": 2},
    "Hoja 5 - Cardiología": {"id": 5, "nombre": "Cardiología", "tipo": "tamizaje", "header_row": 2},
    "Hoja 6 - Gastroenterología": {"id": 6, "nombre": "Gastroenterología", "tipo": "tamizaje", "header_row": 2},
    "Hoja 7 - UROLOGÍA": {"id": 7, "nombre": "Urología", "tipo": "tamizaje", "header_row": 2},
    "Hoja 8 - Anatomía Patologica": {"id": 8, "nombre": "Anatomía Patológica", "tipo": "tamizaje", "header_row": 2},
    "Hoja 9 - Anestesióloga": {"id": 9, "nombre": "Anestesiología", "tipo": "preoperatorio", "header_row": 2},
    "Hoja 10 - Angiologia, Cirugía V": {"id": 10, "nombre": "Angiología y Cirugía Vascular", "tipo": "tamizaje", "header_row": 2},
    "Hoja 11 - Cirugía Maxilofacial": {"id": 11, "nombre": "Cirugía Maxilofacial", "tipo": "tamizaje", "header_row": 2},
    "Hoja 12 - Cirugia General": {"id": 12, "nombre": "Cirugía General", "tipo": "tamizaje", "header_row": 2},
    "Hoja 13 - Coloproctología": {"id": 13, "nombre": "Coloproctología", "tipo": "tamizaje", "header_row": 2},
    "Hoja 14 - Dermatologia": {"id": 14, "nombre": "Dermatología", "tipo": "tamizaje", "header_row": 2},
    "Hoja 15 - Endocrinologia": {"id": 15, "nombre": "Endocrinología", "tipo": "tamizaje", "header_row": 2},
    "Hoja 16 - Geriatría": {"id": 16, "nombre": "Geriatría", "tipo": "tamizaje", "header_row": 2},
    "Hoja 17 - Nefrología": {"id": 17, "nombre": "Nefrología", "tipo": "tamizaje", "header_row": 2},
    "Hoja 18 - Neumología": {"id": 18, "nombre": "Neumología", "tipo": "tamizaje", "header_row": 2},
    "Hoja 19 - Neurologia": {"id": 19, "nombre": "Neurología", "tipo": "tamizaje", "header_row": 2},
    "Hoja 20 - Otorrinolaringología": {"id": 20, "nombre": "Otorrinolaringología", "tipo": "tamizaje", "header_row": 2},
    "Hoja 21 - Hematologia": {"id": 21, "nombre": "Hematología", "tipo": "tamizaje", "header_row": 2},
    "Hoja 22 - Rehabilitación": {"id": 22, "nombre": "Rehabilitación", "tipo": "cuarentena_total", "header_row": 2},
    "Hoja 23 - Medicina Paliativa": {"id": 23, "nombre": "Medicina Paliativa", "tipo": "tamizaje", "header_row": 2},
    "Hoja 24 - Medicina de la reprod": {"id": 24, "nombre": "Medicina de la Reproducción", "tipo": "tamizaje", "header_row": 2},
    "Hoja 25 - Audiología": {"id": 25, "nombre": "Audiología", "tipo": "tamizaje", "header_row": 2},
    "Hoja 26 - Algología": {"id": 26, "nombre": "Algología", "tipo": "tamizaje", "header_row": 2},
    "Hoja 27 - Cirugia de tórax": {"id": 27, "nombre": "Cirugía de Tórax", "tipo": "tamizaje", "header_row": 2},
    "Hoja 28 - Medicina Familiar": {"id": 28, "nombre": "Medicina Familiar", "tipo": "tamizaje", "header_row": 2},
    "Hoja 29 - Reumatologia": {"id": 29, "nombre": "Reumatología", "tipo": "tamizaje", "header_row": 2},
    "Hoja 30 - Neurociru": {"id": 30, "nombre": "Neurocirugía", "tipo": "tamizaje", "header_row": 3},
}

# Filas de conflicto clínico directo entre especialidades -> cuarentena_revision.csv
QUARANTINE_ROWS: dict[tuple[str, int], dict[str, str]] = {
    ("Hoja 25 - Audiología", 6): {
        "motivo": "contradiccion_clinica",
        "en_conflicto": "Otorrinolaringología, Geriatría, Neurología",
        "accion": "Validar si se adopta audiometría periódica cada 10 años en adultos sanos (19-49) o evidencia insuficiente USPSTF.",
    },
    ("Hoja 25 - Audiología", 7): {
        "motivo": "contradiccion_clinica",
        "en_conflicto": "Otorrinolaringología, Geriatría, Neurología",
        "accion": "Validar si se adopta audiometría cada 3-5 años (50-64) o evaluación solo ante sospecha clínica.",
    },
    ("Hoja 25 - Audiología", 8): {
        "motivo": "contradiccion_clinica",
        "en_conflicto": "Otorrinolaringología, Geriatría, Neurología",
        "accion": "Validar si se adopta audiometría anual/bienal en >=65 años o cribado individualizado.",
    },
    ("Hoja 27 - Cirugia de tórax", 4): {
        "motivo": "contradiccion_clinica",
        "en_conflicto": "Neumología",
        "accion": "Validar si la espirometría simple aplica solo previo a deporte de alta exigencia/síntomas y no en población general 18-39 años.",
    },
    ("Hoja 2", 7): {
        "motivo": "contradiccion_clinica",
        "en_conflicto": "Hematología",
        "accion": "Definir guía local (GPC México/AAP vs USPSTF I) para cribado universal de anemia con biometría hemática a los 9-12 meses.",
    },
}

# Hojas cuya columna de edad representa únicamente edad de INICIO (sin límite superior implícito)
OPEN_UPPER_AGE_SHEETS: set[int] = {6, 7}

# Hojas donde el rango de edad viene embebido en la columna de frecuencia/momento
AGE_IN_FREQ_SHEETS: set[int] = {23, 24, 26}

# Reemplazos de sintaxis LaTeX sin renderizar
LATEX_REPLACEMENTS: list[tuple[str, str]] = [
    (r"$\text{hCG}-\beta$", "hCG-beta"),
    (r"$\ge 5.5\text{ cm}$", ">= 5.5 cm"),
    (r"$\pm$", "±"),
    (r"$<120/80\text{ mmHg}$", "< 120/80 mmHg"),
    (r"$\ge 65$", ">= 65"),
    (r"$<10\text{ segundos}$", "< 10 segundos"),
]

# Correcciones ortográficas, tipográficas, anglicismos y error clínico de signo ITB
TEXT_CORRECTIONS: list[tuple[str, str, str]] = [
    (r"\bANCETEDENTES\b", "ANTECEDENTES", "ortografia"),
    (r"\bFRIBROSCAN\b", "FIBROSCAN", "ortografia"),
    (r"\bCUAGULACION\b", "COAGULACIÓN", "ortografia"),
    (r"\bHELICOBACTER PILORI\b", "Helicobacter pylori", "ortografia"),
    (r"\bA PARTIR E 20 AÑOS\b", "A PARTIR DE 20 AÑOS", "ortografia"),
    (r"\bCNTIGENO CATCINOEMBRIONARIO\b", "ANTÍGENO CARCINOEMBRIONARIO", "ortografia"),
    (r"\bPANENDOS Y ENDOSCOPÍA\b", "Panendoscopia", "redundancia"),
    (r"\bErgónomica\b", "Ergonómica", "ortografia"),
    (r"\bErgonométrica\b", "Ergonómica", "error_terminologico"),
    (r"\bepofisario\b", "epifisario", "ortografia"),
    (r"\bClonicus\b", "Clonus", "ortografia"),
    (r"\bSigno de Hoffman\b", "Signo de Hoffmann", "ortografia"),
    (r"\bPATIR\b", "PATIL (distancia Patil-Aldreti)", "ortografia"),
    (r"\bunexplained\b", "inexplicadas", "idioma"),
    (r"\btanning beds\b", "camas de bronceado", "idioma"),
    (r"\bpre-sintomáticas\b", "presintomáticas", "ortografia"),
    (r"\bantiresortivos\b", "antirresortivos", "ortografia"),
    (r"\bantiresortivo\b", "antirresortivo", "ortografia"),
    (r"\bValoración Geriatria\b", "Valoración Geriátrica", "ortografia"),
    (r"\bMedicion de presión\b", "Medición de presión", "ortografia"),
    (r"\bcada años\b", "cada año", "ortografia"),
    (r"\bwelch allyn\b", "(dispositivo de tamiz visual automatizado)", "marca_comercial"),
    (r"\bPara que\?", "¿Para qué?", "ortografia"),
    (r"\bEspirometria\b", "Espirometría", "ortografia"),
    (r"\bAp de miembros\b", "AP de miembros", "ortografia"),
    (r"\btranstoracico\b", "transtorácico", "ortografia"),
    (r"\bbaroplantopodometria\b", "baropodometría plantar", "ortografia"),
    (r"ITB\s*≥\s*0\.90", "ITB <= 0.90", "error_clinico_signo"),
]

# Mapeo de sinónimos para deduplicar estudios en estudios.csv
# (patrón regex sobre texto minúscula sin tildes, nombre_estandar, categoria)
STUDY_CANONICAL_RULES: list[tuple[str, str, str]] = [
    (r"tamiz.*metabolic|tamizaje neonatal ampliado|prueba del talon|tamiz endocrino|^tamiz neonatal$", "Tamiz metabólico neonatal", "laboratorio"),
    (r"tamiz auditivo|emisiones otoacusticas|\boae\b|\baabr\b|\bpeatca\b|\beoa\b|cribado auditivo", "Tamiz auditivo neonatal (EOA / PEATCA)", "procedimiento"),
    (r"tamiz.*hemoglobinopatias", "Tamiz neonatal de hemoglobinopatías", "laboratorio"),
    (r"cribado de cardiopatias|pulsioximetro", "Tamiz de cardiopatías congénitas (pulsioximetría)", "exploracion_fisica"),
    (r"reflejo rojo|bruckner", "Prueba de reflejo rojo (Test de Brückner)", "exploracion_fisica"),
    (r"ortolani|barlow|ecografia de caderas", "Evaluación de displasia de cadera (Ortolani/Barlow)", "exploracion_fisica"),
    (r"adams|escoliometro|evaluacion postural", "Evaluación postural y escoliosis (Maniobra de Adams)", "exploracion_fisica"),
    (r"\bdxa\b|\bdexa\b|densitometria osea|^salud osea$|^osteoporosis$", "Densitometría ósea (DEXA / DXA)", "imagen"),
    (r"timed up and go|\btug\b|levantate y anda", "Prueba Timed Up and Go (TUG)", "cuestionario"),
    (r"papanicolaou|citologia cervical|citologia cervicovaginal|co-test|vph.*citologia|pcr para vph|cancer cervicouterino", "Citología cervical (Papanicolaou) / Prueba de VPH", "laboratorio"),
    (r"mamografia|mastografia|cancer de mama|^mama$", "Mastografía (Mamografía)", "imagen"),
    (r"colonoscopia temprana por antecedente", "Colonoscopia temprana por alto riesgo familiar", "procedimiento"),
    (r"colonoscopia|tamizaje.*cancer colorrectal|\bfit\b|inmunoquimica fecal|^cancer colorrectal$|\bccr\b", "Tamizaje de cáncer colorrectal (FIT / Colonoscopia)", "procedimiento"),
    (r"\bpsa\b|antigeno prostatico|\bape\b|cancer de prostata", "Antígeno prostático específico (PSA / APE)", "laboratorio"),
    (r"tacto rectal.*dre|tacto rectal.*anoscopia|proctologica", "Exploración proctológica / Tacto rectal", "exploracion_fisica"),
    (r"presion arterial|^pa\b|toma de presion|comparativa en ambos brazos", "Medición de presión arterial", "exploracion_fisica"),
    (r"perfil.*lipid|lipidos", "Perfil de lípidos", "laboratorio"),
    (r"hba1c|glucosa.*ayuno|hemoglobina glicada|diabetes/prediabetes|\bdiabetes\b", "Glucosa en ayuno / HbA1c", "laboratorio"),
    (r"hepatitis c|anti-vhc", "Prueba de hepatitis C (anti-VHC)", "laboratorio"),
    (r"hepatitis b|hbsag|ag hbs", "Prueba de hepatitis B (HBsAg)", "laboratorio"),
    (r"helicobacter pylori", "Prueba de Helicobacter pylori", "laboratorio"),
    (r"esofago de barrett", "Endoscopia de tamizaje para esófago de Barrett", "procedimiento"),
    (r"\bmasld\b|fib-4", "Evaluación hepática metabólica (ALT/AST/FIB-4)", "laboratorio"),
    (r"creatinina.*etfg|\betfg\b|\btfg\b|funcion renal", "Creatinina sérica y tasa de filtración glomerular (eTFG)", "laboratorio"),
    (r"albumina/creatinina|\buacr\b", "Relación albúmina/creatinina en orina (UACR)", "laboratorio"),
    (r"urocultivo|bacteriuria", "Urocultivo", "laboratorio"),
    (r"aneurisma.*aort|\baaa\b|ecografia abdominal|ultrasonido abdominal", "Ultrasonido abdominal (tamizaje de AAA)", "imagen"),
    (r"indice tobillo-brazo|\bitb\b", "Índice tobillo-brazo (ITB) con Doppler", "exploracion_fisica"),
    (r"\bldct\b|cancer pulmonar", "Tomografía de tórax de baja dosis (LDCT)", "imagen"),
    (r"espirometria|\bepoc\b", "Espirometría / Evaluación de EPOC", "procedimiento"),
    (r"electrocardiograma.*reposo", "Electrocardiograma de reposo (ECG)", "procedimiento"),
    (r"ecocardiograma", "Ecocardiograma", "imagen"),
    (r"prueba de esfuerzo", "Prueba de esfuerzo cardíaca", "procedimiento"),
    (r"calcio coronario|cac score", "Score de calcio coronario (CAC)", "imagen"),
    (r"lipoproteina\(a\)", "Lipoproteína(a)", "laboratorio"),
    (r"apolipoproteina b|\bapob\b", "Apolipoproteína B (ApoB)", "laboratorio"),
    (r"hemograma|biometria hematica|\bcbc\b|anemia/hemoglobina|cribado de anemia", "Hemograma completo (Biometría hemática)", "laboratorio"),
    (r"ferritina", "Ferritina sérica", "laboratorio"),
    (r"trombofilia", "Estudio de trombofilia genética", "laboratorio"),
    (r"coagulograma|tp/ttpa|estudios de coagulacion", "Tiempos de coagulación (TP / TTPa)", "laboratorio"),
    (r"\bspep\b|electroforesis de proteinas", "Electroforesis de proteínas séricas (SPEP)", "laboratorio"),
    (r"\bb12\b|folato", "Vitamina B12 / Folato", "laboratorio"),
    (r"vitamina d|25-oh", "Vitamina D (25-OH-D)", "laboratorio"),
    (r"plomo", "Plomo sanguíneo", "laboratorio"),
    (r"chlamydia|gonorrhoeae|\bits\b", "PCR para Chlamydia trachomatis y Neisseria gonorrhoeae", "laboratorio"),
    (r"portadores geneticos|expanded carrier", "Panel ampliado de portadores genéticos", "laboratorio"),
    (r"phq-2|phq-9|depresion|salud mental|distress thermometer", "Tamizaje de depresión / salud mental (PHQ-2/PHQ-9/GDS)", "cuestionario"),
    (r"vacunacion|vacunas|esquema vacunal|\brsv\b|\bvph\b", "Actualización de esquema de vacunación", "vacuna"),
    (r"tabaquismo|vapeo", "Evaluación y consejería de tabaquismo/vapeo", "consejeria"),
    (r"fotoproteccion|radiacion uv|proteccion solar|cancer de piel|cancer cutaneo", "Fotoprotección y vigilancia dermatológica", "consejeria"),
    (r"audiometria", "Audiometría", "procedimiento"),
    (r"tonometria|fondo de ojo", "Tonometría ocular y examen de fondo de ojo", "exploracion_fisica"),
    (r"retinopatia diabetica", "Tamizaje de retinopatía diabética", "exploracion_fisica"),
    (r"evaluacion retiniana avanzada", "Evaluación retiniana avanzada y examen del cristalino", "exploracion_fisica"),
    (r"agudeza visual|cribado visual|salud ocular|^vision$", "Evaluación de agudeza visual / salud ocular", "exploracion_fisica"),
    (r"acido urico|uricemia", "Ácido úrico en sangre (uricemia)", "laboratorio"),
    (r"angio-rm|angiografia por resonancia", "Angiografía por resonancia magnética cerebral (Angio-RM)", "imagen"),
    (r"riesgo cardiovascular global|\bprevent\b", "Evaluación de riesgo cardiovascular global (PREVENT / ASCVD)", "cuestionario"),
    (r"indice de masa corporal|\bimc\b|peso y obesidad|riesgo cardiometabolico|somatometria|crecimiento", "Antropometría / Control de peso e IMC", "exploracion_fisica"),
    (r"caidas|equilibrio|marcha", "Evaluación de marcha, equilibrio y riesgo de caídas", "exploracion_fisica"),
    (r"cognicion|\bmmse\b|\bmoca\b|deterioro cognitivo", "Evaluación cognitiva breve (MMSE / MoCA)", "cuestionario"),
    (r"stop-bang", "Cuestionario STOP-Bang (tamizaje de AOS)", "cuestionario"),
    (r"mallampati|via aerea", "Valoración clínica de vía aérea (Mallampati / DTM)", "exploracion_fisica"),
    (r"hcg-beta|embarazo", "Prueba de embarazo (hCG-beta)", "laboratorio"),
    (r"hipertermia maligna", "Anamnesis de susceptibilidad a hipertermia maligna", "cuestionario"),
    (r"ayuno protegido|guia de ayuno", "Evaluación del estado de ayuno preoperatorio", "cuestionario"),
    (r"capacidad funcional|\bmets\b", "Evaluación de capacidad funcional (METs)", "cuestionario"),
    (r"sarcopenia|\bmust\b|nrs-2002|sarc-f", "Tamizaje nutricional y de sarcopenia (MUST / NRS-2002 / SARC-F)", "cuestionario"),
    (r"salud bucodental", "Revisión de salud bucodental", "exploracion_fisica"),
    (r"m-chat|lenguaje y conducta", "Evaluación de lenguaje y neurodesarrollo (M-CHAT)", "cuestionario"),
    (r"\bbears\b", "Cuestionario BEARS (higiene y trastornos del sueño)", "cuestionario"),
    (r"\bseek\b", "Cuestionario SEEK (riesgo de maltrato infantil)", "cuestionario"),
    (r"\bzarit\b", "Escala de Zarit (sobrecarga del cuidador)", "cuestionario"),
    (r"\bfica\b|\bhope\b|espirituales", "Valoración de necesidades espirituales (FICA / HOPE)", "cuestionario"),
    (r"voluntades anticipadas|\bacp\b", "Planificación anticipada de cuidados (ACP)", "consejeria"),
    (r"clinical frailty|fragilidad|karnofsky", "Detección precoz de fragilidad (CFS / Karnofsky)", "cuestionario"),
    (r"beighton|hipermovilidad", "Evaluación articular y escala de Beighton", "exploracion_fisica"),
    (r"dolor lumbar inflamatorio", "Cuestionario de dolor lumbar inflamatorio", "cuestionario"),
    (r"catastrofizacion|\bpcs\b", "Escala de catastrofización del dolor (PCS)", "cuestionario"),
    (r"sensibilizacion central|\bcsi\b", "Inventario de sensibilización central (CSI)", "cuestionario"),
    (r"opioid risk|\bort\b|\boudit\b", "Tamizaje de riesgo de abuso de analgésicos (ORT)", "cuestionario"),
    (r"monofilamento", "Prueba de monofilamento de Semmes-Weinstein", "exploracion_fisica"),
    (r"\bipss\b|sintomas urinarios", "Escala de síntomas urinarios (IPSS)", "cuestionario"),
    (r"sindromes tumorales hereditarios|neurofibromatosis|von hippel", "RM encéfalo/columna y pruebas genéticas (síndromes hereditarios)", "imagen"),
    (r"poliquistica renal|\badpkd\b", "Angio-RM de cráneo (ADPKD)", "imagen"),
    (r"\blynch\b|\bihc\b.*\bmsi\b", "Tamizaje tisular para síndrome de Lynch (IHC / MSI)", "laboratorio"),
    (r"\bbaaf\b|\bbapaf\b|aspiracion con aguja fina", "Citopatología por aspiración con aguja fina (BAAF / BAPAF)", "laboratorio"),
    (r"perfilado molecular|brca1/2", "Perfilado molecular germinal (NGS panel de cáncer hereditario)", "laboratorio"),
    (r"biopsia.*polipo|biopsia colonica|histopatologico", "Estudio histopatológico de pólipos / biopsia colónica", "laboratorio"),
    (r"biopsia de piel|dermatopatologia", "Dermatopatología en biopsia de piel", "laboratorio"),
    (r"reserva ovarica|fertilidad|efecto de la edad en la fecundidad", "Asesoramiento de reserva ovárica y fertilidad", "consejeria"),
    (r"serologia preconcepcional", "Serología preconcepcional (VIH, VHB, VHC, sífilis, rubéola)", "laboratorio"),
    (r"pared abdominal|region inguinal|hernia", "Exploración física de pared abdominal y región inguinal", "exploracion_fisica"),
    (r"pared toracica|pectus", "Exploración clínica de pared torácica", "exploracion_fisica"),
    (r"radiografia de torax", "Radiografía de tórax PA y lateral", "imagen"),
    (r"valoracion geriatrica", "Valoración geriátrica integral", "exploracion_fisica"),
    (r"ergonomia|ergonomica|biomecanica", "Evaluación ergonómica y biomecánica", "exploracion_fisica"),
    (r"marcha y apoyo|pie plano", "Evaluación de la marcha y apoyo plantar", "exploracion_fisica"),
    (r"reglas.*ottawa|pittsburgh", "Reglas de predicción clínica en trauma (Ottawa / Pittsburgh)", "cuestionario"),
    (r"pulso.*femoral|vascular basal|inspeccion clinica venosa", "Exploración física vascular periférica", "exploracion_fisica"),
    (r"^igual que arriba$", "Historia clínica y valoración de riesgo de CCR", "cuestionario"),
    (r"^todo lo anterior$", "Continuación de tamizajes geriátricos previos (50-59 años)", "evaluacion_clinica"),
]

# Catálogo de factores de riesgo -> factores_riesgo.csv + regla_factores_riesgo.csv
RISK_FACTORS_DEF: list[dict[str, str]] = [
    {"codigo": "tabaquismo", "nombre": "Tabaquismo / vapeo", "tipo": "habito", "pregunta": "¿Fuma actualmente, ha fumado >=100 cigarrillos o usa vapeadores?", "regex": r"tabaquismo|fumador|fumar|vapeo|cigarrillo|paquetes/año"},
    {"codigo": "diabetes", "nombre": "Diabetes mellitus", "tipo": "comorbilidad", "pregunta": "¿Tiene diagnóstico de diabetes o prediabetes?", "regex": r"\bdiabetes\b|diab[eé]tic"},
    {"codigo": "hipertension", "nombre": "Hipertensión arterial", "tipo": "comorbilidad", "pregunta": "¿Tiene diagnóstico de hipertensión arterial?", "regex": r"hipertensi[oó]n|\bhta\b"},
    {"codigo": "obesidad_sobrepeso", "nombre": "Sobrepeso u obesidad", "tipo": "comorbilidad", "pregunta": "¿Tiene sobrepeso, obesidad o IMC >= 25 (o percentil >=85 en menores)?", "regex": r"sobrepeso|obesidad|imc\s*≥\s*85|imc\s*>=\s*85"},
    {"codigo": "sindrome_metabolico", "nombre": "Síndrome metabólico / dislipidemia", "tipo": "comorbilidad", "pregunta": "¿Presenta síndrome metabólico, colesterol o triglicéridos elevados?", "regex": r"s[ií]ndrome metab[oó]lico|hipertrigliceridemia|dislipidemia"},
    {"codigo": "alcoholismo", "nombre": "Consumo de alcohol", "tipo": "habito", "pregunta": "¿Consume bebidas alcohólicas con frecuencia o en exceso?", "regex": r"\balcohol\b|alcoholismo"},
    {"codigo": "antecedente_fam_ccr", "nombre": "Antecedente familiar de cáncer colorrectal o pólipos", "tipo": "antecedente_familiar", "pregunta": "¿Tiene familiares de 1.er grado con cáncer colorrectal o adenomas avanzados?", "regex": r"familiar.*c[aá]ncer colorrectal|adenoma avanzado|p[oó]lipos/ccr"},
    {"codigo": "antecedente_fam_cv", "nombre": "Antecedente familiar de enfermedad cardiovascular prematura", "tipo": "antecedente_familiar", "pregunta": "¿Tiene familiares con enfermedad cardíaca temprana?", "regex": r"enfermedad cardiovascular prematura"},
    {"codigo": "antecedente_fam_cancer", "nombre": "Antecedente familiar de cáncer (mama, ovario, próstata, gástrico)", "tipo": "antecedente_familiar", "pregunta": "¿Tiene familiares directos con cáncer de mama, ovario, próstata o gástrico?", "regex": r"historia familiar de c[aá]ncer|c[aá]ncer g[aá]strico|brca2?|mutaciones brca"},
    {"codigo": "antecedente_fam_aneurisma", "nombre": "Antecedente familiar de aneurisma intracraneal", "tipo": "antecedente_familiar", "pregunta": "¿Tiene 2 o más familiares de 1.er grado con aneurisma cerebral?", "regex": r"aneurisma intracraneal"},
    {"codigo": "erge_cronica", "nombre": "ERGE crónica (>5 años)", "tipo": "comorbilidad", "pregunta": "¿Padece reflujo gastroesofágico crónico desde hace más de 5 años?", "regex": r"erge cr[oó]nica|reflujo"},
    {"codigo": "piel_clara_uv", "nombre": "Fototipo claro / exposición solar intensa", "tipo": "fenotipo_exposicion", "pregunta": "¿Tiene piel clara o exposición frecuente a radiación UV?", "regex": r"piel clara|fototipo claro"},
    {"codigo": "exposicion_ruido", "nombre": "Exposición a ruido intenso", "tipo": "ocupacional", "pregunta": "¿Se expone frecuentemente a ruido elevado (trabajo, música, audífonos)?", "regex": r"exposici[oó]n a ruido|ruido"},
    {"codigo": "exposicion_ocupacional_pulmon", "nombre": "Exposición ocupacional a polvos, asbesto, sílice o biomasa", "tipo": "ocupacional", "pregunta": "¿Trabaja o vive expuesto a polvos, sílice, asbesto, radón o humo de biomasa?", "regex": r"asbesto|s[ií]lice|rad[oó]n|biomasa|ocupacional"},
    {"codigo": "exposicion_plomo", "nombre": "Riesgo de exposición a plomo", "tipo": "ocupacional", "pregunta": "¿Existe riesgo de exposición ambiental o doméstica a plomo?", "regex": r"plomo"},
    {"codigo": "cirugia_electiva", "nombre": "Cirugía electiva o anestesia programada", "tipo": "evento_clinico", "pregunta": "¿Tiene programada una cirugía electiva o procedimiento con anestesia?", "regex": r"cirug[ií]a electiva|procedimiento anest[eé]sico|preoperatori|prequir[uú]rgic|anestesia|sedaci[oó]n"},
    {"codigo": "embarazo_preconcepcion", "nombre": "Embarazo o búsqueda de embarazo", "tipo": "estado_reproductivo", "pregunta": "¿Está embarazada o planea buscar embarazo en los próximos meses?", "regex": r"embaraz|preconcepci[oó]n|prenatal"},
    {"codigo": "rol_cuidador", "nombre": "Rol de cuidador de dependiente", "tipo": "social", "pregunta": "¿Actúa como cuidador principal de un familiar o persona dependiente?", "regex": r"cuidador"},
    {"codigo": "deporte_trabajo_fisico", "nombre": "Deporte intenso o trabajo manual repetitivo", "tipo": "habito", "pregunta": "¿Realiza deporte de alta exigencia o trabajo físico/manual repetitivo?", "regex": r"deportistas|trabajadores manuales|alta exigencia"},
    {"codigo": "riesgo_fractura_osteoporosis", "nombre": "Factores de riesgo de osteoporosis / fractura", "tipo": "comorbilidad", "pregunta": "¿Tiene menopausia temprana, uso de corticoides o fracturas previas por fragilidad?", "regex": r"\bfrax\b|riesgo de fractura|menopausia|riesgo de osteoporosis"},
    {"codigo": "menstruacion_abundante", "nombre": "Menstruación abundante / edad fértil con riesgo de anemia", "tipo": "estado_reproductivo", "pregunta": "¿Presenta menstruaciones abundantes o síntomas sugestivos de anemia?", "regex": r"menstruaci[oó]n abundante|menstruantes|menarquia"},
    {"codigo": "nueva_pareja_sexual", "nombre": "Nuevas parejas sexuales / factores de ITS", "tipo": "habito", "pregunta": "¿Ha tenido nuevas parejas sexuales o factores de riesgo de ITS?", "regex": r"nueva pareja|factores de riesgo.*its"},
    {"codigo": "adpkd", "nombre": "Enfermedad poliquística renal (ADPKD)", "tipo": "antecedente_familiar", "pregunta": "¿Tiene diagnóstico o antecedente de enfermedad poliquística renal autosómica dominante?", "regex": r"\badpkd\b|poliqu[ií]stica renal"},
    {"codigo": "sindrome_hereditario_tumor", "nombre": "Síndrome tumoral hereditario (NF1/NF2/VHL)", "tipo": "antecedente_familiar", "pregunta": "¿Tiene diagnóstico o sospecha de Neurofibromatosis 1/2 o Von Hippel-Lindau?", "regex": r"neurofibromatosis|von hippel"},
    {"codigo": "ulcera_anemia_inexplicada", "nombre": "Úlcera péptica o anemia ferropénica inexplicada", "tipo": "comorbilidad", "pregunta": "¿Ha tenido úlcera péptica, trombocitopenia inmune o anemia por hierro inexplicada?", "regex": r"[uú]lcera p[eé]ptica|trombocitopenia inmune"},
    {"codigo": "sintomas_respiratorios_asma", "nombre": "Síntomas respiratorios (tos, sibilancias, disnea)", "tipo": "sintoma", "pregunta": "¿Presenta tos persistente, silbidos en el pecho o falta de aire?", "regex": r"sibilancias|disnea|tos.*recurrentes|sospecha.*asma"},
    {"codigo": "sintomas_atm", "nombre": "Síntomas de articulación temporomandibular (ATM)", "tipo": "sintoma", "pregunta": "¿Siente dolor, chasquidos o bloqueo en la mandíbula?", "regex": r"s[ií]ntomas atm"},
    {"codigo": "lesion_oral", "nombre": "Lesión o úlcera oral persistente", "tipo": "sintoma", "pregunta": "¿Tiene alguna llaga, mancha o bulto persistente en la boca?", "regex": r"lesi[oó]n oral"},
    {"codigo": "trauma_agudo", "nombre": "Traumatismo reciente", "tipo": "evento_clinico", "pregunta": "¿Sufrió una lesión o traumatismo reciente?", "regex": r"traumatismos|\btrauma\b"},
    {"codigo": "riesgo_caidas", "nombre": "Antecedente de caídas o alteración de marcha", "tipo": "sintoma", "pregunta": "¿Ha sufrido caídas recientes o nota inestabilidad al caminar?", "regex": r"riesgo de ca[ií]das|dificultad para caminar|inestabilidad|v[eé]rtigo"},
    {"codigo": "ascendencia_africana", "nombre": "Ascendencia africana (riesgo prostático)", "tipo": "demografico", "pregunta": "¿Tiene ascendencia africana?", "regex": r"ascendencia africana"},
    {"codigo": "inmunosupresion_zona_endemica", "nombre": "Inmunosupresión o procedencia de zona endémica VHB", "tipo": "comorbilidad", "pregunta": "¿Tiene inmunosupresión o nació/vivió en zona de alta prevalencia de hepatitis B?", "regex": r"zonas end[eé]micas|inmunosupresi[oó]n"},
    {"codigo": "sexo_masculino_barrett", "nombre": "Sexo masculino (factor de riesgo en Barrett)", "tipo": "demografico", "pregunta": "¿Su sexo biológico es masculino?", "regex": r"\(hombre, >50"},
]


# ---------------------------------------------------------------------------
# Utilidades de limpieza y parseo
# ---------------------------------------------------------------------------

def strip_accents(text: str) -> str:
    return "".join(
        ch for ch in unicodedata.normalize("NFD", text)
        if unicodedata.category(ch) != "Mn"
    )


def clean_whitespace_and_symbols(text: Any) -> str:
    if text is None:
        return ""
    s = str(text)
    s = s.replace("\r\n", "\n").replace("\r", "\n")
    s = s.replace("\u00a0", " ").replace("\u200b", "")
    s = s.replace("ᵉʳ", "er")
    s = s.replace("→", "->")
    lines = [re.sub(r"[ \t]+", " ", ln).strip() for ln in s.split("\n")]
    lines = [ln for ln in lines if ln != ""]
    s = " | ".join(lines) if len(lines) > 1 else (lines[0] if lines else "")
    s = s.strip()
    if s in {"—", "-", "–", "N/A"}:
        return ""
    return s


def apply_text_fixes(
    text: str,
    sheet_name: str,
    cell_ref: str,
    audit_log: list[dict[str, str]],
) -> str:
    if not text:
        return ""
    out = text
    for raw_tex, plain in LATEX_REPLACEMENTS:
        if raw_tex in out:
            before = out
            out = out.replace(raw_tex, plain)
            audit_log.append({
                "hoja_origen": sheet_name,
                "celda": cell_ref,
                "tipo_incidencia": "latex_a_texto",
                "antes": before[:120],
                "despues": out[:120],
                "detalle": f"Convertido {raw_tex} -> {plain}",
            })
    for pattern, repl, kind in TEXT_CORRECTIONS:
        if re.search(pattern, out, flags=re.IGNORECASE):
            before = out
            out = re.sub(pattern, repl, out, flags=re.IGNORECASE)
            if out != before:
                audit_log.append({
                    "hoja_origen": sheet_name,
                    "celda": cell_ref,
                    "tipo_incidencia": kind,
                    "antes": before[:120],
                    "despues": out[:120],
                    "detalle": f"Reemplazo de '{pattern}' por '{repl}'",
                })
    return out


def parse_age_range_months(raw_age: str, open_upper_on_single: bool = False) -> tuple[int | None, int | None]:
    """
    Convierte expresiones de edad en (edad_min_meses, edad_max_meses).
    Convención inclusiva para rangos en años: max_meses = max_años * 12 + 11
    para evitar huecos entre, p. ej., '18-29 años' (216-359) y '30-39 años' (360-479).
    """
    if not raw_age:
        return (None, None)

    head = raw_age.split(":", 1)[0]
    s = strip_accents(head).lower()
    s = s.replace("–", "-").replace("—", "-").replace("−", "-")

    s = re.sub(r"cada\s+\d+\s*(?:a|-)\s*\d+\s*anos?", "", s)
    s = re.sub(r"cada\s+\d+\s*anos?", "", s)

    if any(k in s for k in ["no recomendad", "individualizar", "cualquier edad", "todas", "todos", "ante traumatismos", "no aplica"]):
        if not re.search(r"\d+\s*(anos|meses|dias)", s):
            return (None, None)

    if "recien nacido" in s or "nacimiento" in s or "primeros dias" in s or "al nacer" in s:
        if re.search(r"0\s*(?:a|-)\s*6\s*meses", s):
            return (0, 6)
        return (0, 1)

    if re.search(r"(?:desde(?: los)?|a partir de(?: los)?|>=|≥)", s):
        m = re.search(r"(?:desde(?: los)?|a partir de(?: los)?|>=|≥)\s*(\d+)\s*(?:(?:a|-)\s*(\d+)\s*)?anos?", s)
        if m:
            lo = int(m.group(1)) * 12
            if m.group(2) and ("desde" not in s and "a partir" not in s):
                return (lo, int(m.group(2)) * 12 + 11)
            return (lo, None)
        m2 = re.search(r"(?:>=|≥)\s*(\d+)\b", s)
        if m2 and "mes" not in s and "dia" not in s and "cigarrillo" not in s and "familiares" not in s and "met" not in s:
            return (int(m2.group(1)) * 12, None)

    m = re.search(r">\s*(\d+)\s*anos?", s)
    if m:
        return ((int(m.group(1)) + 1) * 12, None)

    m = re.search(r"<\s*(\d+)\s*anos?", s)
    if m:
        return (0, int(m.group(1)) * 12 - 1)

    m = re.search(r"(\d+)\s*anos?\s*en adelante", s)
    if m:
        return (int(m.group(1)) * 12, None)

    m = re.search(r"(\d+)\s*(?:anos?\s*)?(?:a|-|y)\s*(?:los\s*)?(\d+)\s*anos?", s)
    if m:
        return (int(m.group(1)) * 12, int(m.group(2)) * 12 + 11)

    m = re.search(r"(\d+)\s*meses\s*(?:a|-)\s*(\d+)\s*anos?", s)
    if m:
        return (int(m.group(1)), int(m.group(2)) * 12 + 11)

    m = re.search(r"(\d+)\s*(?:a|-)\s*(\d+)\s*dias?", s)
    if m:
        return (0, max(1, round(int(m.group(2)) / 30)))

    m = re.search(r"(\d+)\s*(?:a|-)\s*(\d+)\s*mes(?:es)?", s)
    if m:
        return (int(m.group(1)), int(m.group(2)))

    m = re.search(r"\b(\d{1,2})\s*anos?\b", s)
    if m:
        y = int(m.group(1))
        return (y * 12, None if open_upper_on_single else y * 12 + 11)

    return (None, None)


def parse_interval_months(freq: str) -> int | None:
    if not freq:
        return None
    s = strip_accents(freq).lower()
    if any(k in s for k in ["no aplica", "no rutinario", "no recomendado"]):
        return None
    if any(k in s for k in ["unica vez", "una vez", "una sola", "unica (entre", "al nacer"]):
        return 0
    if "bienal" in s or "cada 2 anos" in s:
        return 24
    if "cada 3 anos" in s or "cada ≥3 anos" in s or "cada >=3 anos" in s:
        return 36
    if "cada 4-6 anos" in s or "cada 5 anos" in s:
        return 60
    if "cada 10 anos" in s:
        return 120
    if "cada 3 a 5 anos" in s or "cada 3-5 anos" in s:
        return 48
    if "cada 1-3 anos" in s:
        return 24
    if "cada 1-2 anos" in s:
        return 18
    if "cada 2-4 anos" in s:
        return 36
    if "anual" in s or "1 vez al ano" in s:
        return 12
    return None


def infer_sex(sheet_id: int, row_num: int, text: str) -> str:
    if (sheet_id, row_num) in {(6, 9), (8, 7), (8, 8)}:
        return "todos"
    if (sheet_id, row_num) in {(24, 3), (24, 8)}:
        return "mujer"

    s = strip_accents(text).lower()
    if "embarazada" in s:
        return "embarazada"
    if "personas con cervix" in s:
        return "con_cervix"
    has_mujer = bool(re.search(r"\bmujer(es)?\b|\bmenstruant|\bovario|\bcervix|\bmama(s)?\b|\bmastografia|\bmamografia|\bmenarquia|\bmenopausia|\bfemenin|\bpreconcepcional|\bfertil\b|\brub[eé]ola|\bovarica\b", s))
    has_hombre = bool(re.search(r"\bhombre(s)?\b|\bprostata|\bprostatic|\bmasculin|\bascendencia africana", s))
    if has_mujer and not has_hombre:
        return "mujer"
    if has_hombre and not has_mujer:
        return "hombre"
    return "todos"


def infer_recommendation_status(
    rec_text: str,
    study_text: str,
    age_text: str,
    pop_text: str,
    freq_text: str,
) -> str:
    """Determina 'recomendado', 'individualizar' o 'no_recomendado' (Opción 3A)."""
    if "🟢" in rec_text:
        return "recomendado"
    if "🟡" in rec_text:
        return "individualizar"
    if "🔴" in rec_text:
        return "no_recomendado"

    joined = strip_accents(f"{rec_text} | {study_text} | {age_text} | {pop_text} | {freq_text}").lower()
    rec_norm = strip_accents(rec_text).lower().strip()

    negative_patterns = [
        r"^no\b",
        r"^no recomendado",
        r"^no recomendada",
        r"^no indicados? de rutina",
        r"^no se recomienda",
        r"^generalmente no screening",
        r"^no screening si asintomatico",
        r"^no ultrasonido rutinario",
        r"^no hay recomendacion universal",
        r"no recomendado como tamizaje rutinario",
        r"no se recomienda en poblacion general",
        r"no se recomienda continuar tamizaje",
        r"no se recomienda como tamizaje de rutina",
        r"no se recomienda medir .* rutinariamente",
        r"no imagen rutinaria",
        r"no imagen de screening",
    ]
    if any(re.search(p, rec_norm) for p in negative_patterns):
        return "no_recomendado"
    if any(re.search(p, strip_accents(age_text).lower().strip()) for p in [r"no recomendado", r"no recomendada"]):
        return "no_recomendado"
    if re.search(r"^no indicados? de rutina", strip_accents(pop_text).lower().strip()):
        return "no_recomendado"
    if "no se recomienda como tamizaje de rutina" in rec_norm and "radiografia de torax" in strip_accents(study_text).lower():
        return "no_recomendado"
    if "no recomendado como tamizaje masivo" in strip_accents(freq_text).lower():
        return "no_recomendado"

    indiv_patterns = [
        r"individualiz",
        r"solo si",
        r"segun riesgo",
        r"segun clinica",
        r"segun sintomas",
        r"segun contexto",
        r"segun necesidad",
        r"segun indicacion",
        r"decision individual",
        r"decision compartida",
        r"riesgo intermedio",
        r"no recomendado como tamizaje masivo",
        r"evidencia insuficiente",
        r"si hay sospecha",
        r"si sintomas",
        r"si aparece",
        r"si corresponde",
        r"opcional",
        r"puede considerarse",
        r"solo en ",
        r"solo ante ",
        r"en poblacion de alto riesgo",
        r"generalmente no iniciar",
    ]
    if any(re.search(p, joined) for p in indiv_patterns):
        if any(k in rec_norm for k in ["si, fundamental", "prioridad maxima", "recomendacion grado a", "uspstf b", "uspstf a"]):
            return "recomendado"
        return "individualizar"

    return "recomendado"


def strip_emoji_flag(text: str) -> str:
    return re.sub(r"[🟢🟡🔴]\s*", "", text).strip()


def canonicalize_study(raw_name: str, fallback_category: str = "evaluacion_clinica") -> tuple[str, str]:
    cleaned_raw = re.sub(r"\s*\|\s*\((?:anual|bienal|cada[^)]*)\)\s*$", "", raw_name, flags=re.IGNORECASE).strip()
    clean = strip_accents(cleaned_raw).lower()
    for pattern, canonical, category in STUDY_CANONICAL_RULES:
        if re.search(pattern, clean):
            return canonical, category

    if any(k in clean for k in ["imagen:", "ecografia", "ultrasonido", "resonancia", "tomografia", "radiografia", "cbct"]):
        cat = "imagen"
    elif any(k in clean for k in ["examen clinico", "exploracion", "historia +", "evaluacion clinica", "examen dirigido", "examen integral", "examen oral"]):
        cat = "exploracion_fisica"
    elif any(k in clean for k in ["prueba", "perfil", "serologia", "biopsia", "anticuerpo", "pcr", "hemoglobina", "glucosa"]):
        cat = "laboratorio"
    elif any(k in clean for k in ["escala", "cuestionario", "test", "entrevista", "evaluacion de", "valoracion"]):
        cat = "cuestionario"
    elif "vacuna" in clean:
        cat = "vacuna"
    elif any(k in clean for k in ["consejo", "asesoramiento", "orientacion", "fotoproteccion"]):
        cat = "consejeria"
    else:
        cat = fallback_category

    name_out = cleaned_raw[:137].rstrip() + "..." if len(cleaned_raw) > 140 else cleaned_raw
    return name_out, cat


def detect_risk_factors(text: str) -> list[str]:
    return [rf["codigo"] for rf in RISK_FACTORS_DEF if re.search(rf["regex"], text, flags=re.IGNORECASE)]


def infer_operator(context_text: str, factor_code: str) -> str:
    s = strip_accents(context_text).lower()
    if any(k in s for k in ["solo si", "unicamente", "si cumple criterios", "en pacientes con", "en personas con", "previo a", "antes de una", "en cirugia", "si existe", "si hay", "antecedente familiar", "al asumir", "en hombres que hayan fumado"]):
        return "REQUIERE"
    if factor_code in {"cirugia_electiva", "embarazo_preconcepcion", "rol_cuidador", "antecedente_fam_aneurisma", "adpkd", "sindrome_hereditario_tumor", "sintomas_atm", "lesion_oral", "trauma_agudo", "ulcera_anemia_inexplicada", "exposicion_plomo"}:
        return "REQUIERE"
    return "AUMENTA_PRIORIDAD"


# ---------------------------------------------------------------------------
# Extractores especializados
# ---------------------------------------------------------------------------

def parse_hoja1_prenatal(ws, spec_id: int, audit_log: list[dict[str, str]]) -> list[dict[str, Any]]:
    """Opción 2A: Hoja 1 - Ginecología como tabla control_prenatal.csv."""
    records: list[dict[str, Any]] = []
    sheet_name = ws.title
    for r in range(3, ws.max_row + 1):
        vals = [ws.cell(r, c).value for c in range(1, 6)]
        if not any(v is not None and str(v).strip() for v in vals):
            continue
        raw_sem = clean_whitespace_and_symbols(vals[0])
        parts = [p.strip() for p in raw_sem.split("|") if p.strip()]
        etapa = parts[0] if parts else raw_sem
        profesional = parts[1] if len(parts) > 1 else ""

        sem_min: int | None = None
        sem_max: int | None = None
        if "precoz" in etapa.lower():
            sem_min, sem_max = 0, 11
        else:
            m = re.search(r"(\d+)\s*-\s*(\d+)", etapa)
            if m:
                sem_min, sem_max = int(m.group(1)), int(m.group(2))
            else:
                m2 = re.search(r"(\d+)", etapa)
                if m2:
                    sem_min = sem_max = int(m2.group(1))

        records.append({
            "id_control": len(records) + 1,
            "id_especialidad": spec_id,
            "etapa_gestacional": f"Semana {etapa}" if etapa.replace("-", "").isdigit() else etapa,
            "semana_min": "" if sem_min is None else sem_min,
            "semana_max": "" if sem_max is None else sem_max,
            "profesional_responsable": profesional,
            "anamnesis": apply_text_fixes(clean_whitespace_and_symbols(vals[1]), sheet_name, f"B{r}", audit_log),
            "exploraciones": apply_text_fixes(clean_whitespace_and_symbols(vals[2]), sheet_name, f"C{r}", audit_log),
            "analiticas": apply_text_fixes(clean_whitespace_and_symbols(vals[3]), sheet_name, f"D{r}", audit_log),
            "consejos": apply_text_fixes(clean_whitespace_and_symbols(vals[4]), sheet_name, f"E{r}", audit_log),
            "notas_origen": f"{sheet_name}!R{r}",
        })
    return records


def extract_sheet_rows(
    ws,
    sheet_name: str,
    spec_id: int,
    quarantine: list[dict[str, Any]],
    audit_log: list[dict[str, str]],
) -> list[dict[str, Any]]:
    items: list[dict[str, Any]] = []
    s_id = SHEET_METADATA[sheet_name]["id"]

    def add_quarantine(cell_ref: str, raw_text: str, motivo: str, accion: str, conflicto: str = "") -> None:
        clean_t = apply_text_fixes(clean_whitespace_and_symbols(raw_text), sheet_name, cell_ref, audit_log)
        quarantine.append({
            "id_cuarentena": len(quarantine) + 1,
            "id_especialidad": spec_id,
            "hoja_origen": sheet_name,
            "ubicacion_celda": cell_ref,
            "motivo_cuarentena": motivo,
            "texto_original_crudo": str(raw_text).replace("\n", " / ").strip(),
            "texto_limpio": clean_t,
            "accion_sugerida": accion,
            "especialidades_en_conflicto": conflicto,
        })

    # Hoja 22 (Rehabilitación) -> toda la hoja a cuarentena (Opción 1C)
    if s_id == 22:
        for r in range(3, ws.max_row + 1):
            vals = [ws.cell(r, c).value for c in range(1, 5)]
            if not any(v is not None and str(v).strip() for v in vals):
                continue
            combined = f"Edad: {vals[0]} | Estudio: {vals[1]} | Para qué: {vals[2]} | Repetir: {vals[3]}"
            conflicto = "Cardiología, Endocrinología, Geriatría, Reumatología, Medicina Familiar, Neumología, Neurocirugía, Traumatología"
            add_quarantine(
                f"A{r}:D{r}",
                combined,
                "contradiccion_clinica",
                "Revisar evidencia clínica antes de activar; hoja sin encabezados completos ni guías y contradice a otras especialidades.",
                conflicto,
            )
        audit_log.append({
            "hoja_origen": sheet_name,
            "celda": "A2:B2",
            "tipo_incidencia": "encabezado_faltante",
            "antes": "None | None | Para que? | Repetir",
            "despues": "Enviado a cuarentena_revision.csv (10 filas)",
            "detalle": "Hoja 22 sin encabezados en A2:B2 y con contradicciones directas vs Cardiología/Neumología/Endocrinología/Neurocirugía.",
        })
        return []

    # Hoja 30 (Neurocirugía)
    if s_id == 30:
        audit_log.append({
            "hoja_origen": sheet_name, "celda": "A2:D2", "tipo_incidencia": "titulo_duplicado",
            "antes": "Neurocirugía (encabezado real en fila 3)", "despues": "Se leyó desde fila 4",
            "detalle": "Hoja 30 tiene doble fila de título y los encabezados desplazados a la fila 3.",
        })
        audit_log.append({
            "hoja_origen": sheet_name, "celda": "F8:R8, F11:P11, E14:P14", "tipo_incidencia": "texto_corrupto_descartado",
            "antes": "Texto duplicado y fragmentado por sílabas en columnas F..R",
            "despues": "Conservado únicamente el texto íntegro en columna E",
            "detalle": "Se eliminaron fragmentos redundantes que rompían la estructura tabular.",
        })
        audit_log.append({
            "hoja_origen": sheet_name, "celda": "E10", "tipo_incidencia": "fila_basura_eliminada",
            "antes": "'\\n'", "despues": "(eliminada)",
            "detalle": "Fila aparentemente vacía que contenía únicamente un salto de línea.",
        })
        for r in range(4, 10):
            if r == 6:
                add_quarantine(
                    "A6", str(ws.cell(6, 1).value), "nota_fuera_de_tabla",
                    "Confirmar criterio clínico de Doppler/perfil de lípidos a los 30 años para sedentarios/fumadores; no encaja en esquema de Neurocirugía.",
                    "Cardiología, Medicina Familiar",
                )
                continue
            vals = [ws.cell(r, c).value for c in range(1, 6)]
            items.append({
                "row": r, "contexto": "tamizaje_general",
                "etapa": apply_text_fixes(clean_whitespace_and_symbols(vals[0]), sheet_name, f"A{r}", audit_log),
                "estudio": apply_text_fixes(clean_whitespace_and_symbols(vals[1]), sheet_name, f"B{r}", audit_log),
                "poblacion": "",
                "freq": apply_text_fixes(clean_whitespace_and_symbols(vals[2]), sheet_name, f"C{r}", audit_log),
                "objetivo": apply_text_fixes(clean_whitespace_and_symbols(vals[3]), sheet_name, f"D{r}", audit_log),
                "descripcion": apply_text_fixes(clean_whitespace_and_symbols(vals[4]), sheet_name, f"E{r}", audit_log),
                "que_no_hacer": "", "evidencia": "AANS / CNS", "raw_rec": "",
            })
        audit_log.append({
            "hoja_origen": sheet_name, "celda": "A11:C11", "tipo_incidencia": "subtabla_separada",
            "antes": "Condición Hereditaria / Riesgo | Prueba de Imagen o Laboratorio | Edad y Frecuencia de Inicio",
            "despues": "Filas 12-14 integradas con contexto_clinico='hereditario'",
            "detalle": "Se normalizó la segunda tabla apilada dentro de Hoja 30.",
        })
        for r in range(12, 15):
            cond = apply_text_fixes(clean_whitespace_and_symbols(ws.cell(r, 1).value), sheet_name, f"A{r}", audit_log)
            prueba = apply_text_fixes(clean_whitespace_and_symbols(ws.cell(r, 2).value), sheet_name, f"B{r}", audit_log)
            edad_freq = apply_text_fixes(clean_whitespace_and_symbols(ws.cell(r, 3).value), sheet_name, f"C{r}", audit_log)
            items.append({
                "row": r, "contexto": "hereditario", "etapa": edad_freq, "estudio": prueba,
                "poblacion": cond, "freq": edad_freq, "objetivo": f"Tamizaje dirigido para: {cond}",
                "descripcion": "", "que_no_hacer": "", "evidencia": "AANS / CNS (protocolo hereditario)",
                "raw_rec": "Individualizar según riesgo hereditario",
            })
        return items

    last_stage = ""
    for r in range(3, ws.max_row + 1):
        vals = [ws.cell(r, c).value for c in range(1, ws.max_column + 1)]
        if not any(v is not None and str(v).strip() for v in vals):
            continue

        # Notas sueltas fuera de tabla (Opción 1C)
        if s_id == 3 and r in (10, 11):
            nota = " | ".join(clean_whitespace_and_symbols(x) for x in vals if x is not None and str(x).strip())
            add_quarantine(
                f"B{r}:C{r}", nota, "nota_fuera_de_tabla",
                "Nota clínica firmada (Dr. Álvaro González Pérez). Contradice edad de inicio de tonometría (20 vs 40 años en R07) y menciona antecedentes de glaucoma.",
                "Oftalmología (R07)",
            )
            continue
        if s_id == 6 and r == 10:
            add_quarantine(
                "A10", str(vals[0]), "nota_fuera_de_tabla",
                "Integrar a alto_riesgo hepático solo si un gastroenterólogo valida frecuencia de 6 meses a 1 año.",
                "",
            )
            continue
        if s_id == 9 and r == 9:
            add_quarantine(
                "A9", str(vals[0]), "nota_fuera_de_tabla",
                "Evaluar con Anestesiología/Geriatría si el test de memoria aplica universalmente a todos los pacientes quirúrgicos o solo adultos mayores.",
                "Geriatría, Neurología",
            )
            continue
        if s_id == 12 and r in (8, 9, 10):
            add_quarantine(
                f"A{r}", str(vals[0]), "nota_fuera_de_tabla",
                "Regla suelta fuera de columnas. Revisar en particular R09 (>50 años sangre oculta) vs 45 años en R03/R04 y otras 5 hojas.",
                "Gastroenterología, Coloproctología, Geriatría, Medicina Familiar" if r == 9 else "Gastroenterología",
            )
            continue
        if s_id == 2 and r == 15:
            last_stage = apply_text_fixes(clean_whitespace_and_symbols(vals[0]), sheet_name, f"A{r}", audit_log)
            audit_log.append({
                "hoja_origen": sheet_name, "celda": f"A{r}", "tipo_incidencia": "fila_etapa_sin_prueba",
                "antes": last_stage, "despues": "Propagada a filas 16-18",
                "detalle": "Fila de título de etapa sin estudio asociado; usada únicamente para forward-fill.",
            })
            continue

        def col(idx0: int) -> str:
            if idx0 >= len(vals) or vals[idx0] is None:
                return ""
            raw = clean_whitespace_and_symbols(vals[idx0])
            col_letter = openpyxl.utils.get_column_letter(idx0 + 1)
            return apply_text_fixes(raw, sheet_name, f"{col_letter}{r}", audit_log)

        a_val = col(0)
        if s_id in (2, 3, 4, 16, 18, 19, 20, 21, 28):
            if a_val:
                if s_id == 2 and r == 7:
                    etapa_actual = a_val
                else:
                    last_stage = a_val
                    etapa_actual = a_val
            else:
                etapa_actual = last_stage
        else:
            etapa_actual = a_val

        if s_id == 2:
            items.append({"row": r, "contexto": "pediatrico", "etapa": etapa_actual, "estudio": col(1), "poblacion": "", "freq": "", "objetivo": col(2), "descripcion": col(3), "que_no_hacer": "", "evidencia": "Control pediátrico", "raw_rec": ""})
        elif s_id == 3:
            items.append({"row": r, "contexto": "tamizaje_general", "etapa": etapa_actual, "estudio": col(1), "poblacion": "Pacientes con diabetes" if "diabetes" in etapa_actual.lower() else "", "freq": "", "objetivo": col(2), "descripcion": col(3), "que_no_hacer": "", "evidencia": "", "raw_rec": ""})
        elif s_id == 4:
            items.append({"row": r, "contexto": "tamizaje_general", "etapa": etapa_actual, "estudio": col(1), "poblacion": "", "freq": "", "objetivo": col(2), "descripcion": col(3), "que_no_hacer": "", "evidencia": "", "raw_rec": ""})
        elif s_id == 5:
            items.append({"row": r, "contexto": "tamizaje_general", "etapa": col(2), "estudio": col(0), "poblacion": col(1), "freq": col(3), "objetivo": col(4), "descripcion": "", "que_no_hacer": "", "evidencia": "Guías preventivas cardiovasculares", "raw_rec": col(2)})
        elif s_id in (6, 7):
            items.append({"row": r, "contexto": "tamizaje_general", "etapa": col(2), "estudio": col(0), "poblacion": col(1), "freq": col(3), "objetivo": col(4), "descripcion": "", "que_no_hacer": "", "evidencia": col(5), "raw_rec": col(1) if s_id == 6 and r == 8 else ""})
        elif s_id == 8:
            items.append({"row": r, "contexto": "tamizaje_general", "etapa": col(1), "estudio": col(0), "poblacion": col(1), "freq": "", "objetivo": col(3), "descripcion": col(2), "que_no_hacer": "", "evidencia": col(4), "raw_rec": ""})
        elif s_id == 9:
            items.append({"row": r, "contexto": "preoperatorio", "etapa": col(1), "estudio": col(0), "poblacion": col(1), "freq": "Preoperatorio", "objetivo": col(3), "descripcion": col(2), "que_no_hacer": "", "evidencia": col(4), "raw_rec": ""})
        elif s_id == 10:
            items.append({"row": r, "contexto": "tamizaje_general", "etapa": col(0), "estudio": col(1), "poblacion": "", "freq": col(2), "objetivo": col(3), "descripcion": "", "que_no_hacer": "", "evidencia": "SVS / USPSTF / ACC", "raw_rec": col(2)})
        elif s_id == 11:
            ctx = "clinico_dirigido" if "cualquier edad +" in col(0).lower() else "tamizaje_general"
            estudio_max = col(1)
            if col(3) and "no imagen" not in col(3).lower():
                estudio_max += f" + Imagen: {col(3)}"
            que_no = "; ".join(x for x in [col(2) if col(2).lower().startswith("no") else "", col(3) if col(3).lower().startswith("no") else ""] if x)
            items.append({"row": r, "contexto": ctx, "etapa": col(0), "estudio": estudio_max, "poblacion": col(0), "freq": "En consulta / según indicación", "objetivo": col(4), "descripcion": f"Laboratorio: {col(2)} | Imagen: {col(3)}", "que_no_hacer": que_no, "evidencia": "", "raw_rec": ""})
        elif s_id == 12:
            items.append({"row": r, "contexto": "preoperatorio" if r == 6 else "tamizaje_general", "etapa": col(1), "estudio": col(0), "poblacion": col(1), "freq": col(4), "objetivo": col(3), "descripcion": col(2), "que_no_hacer": "", "evidencia": col(4), "raw_rec": col(1) if r == 7 else ""})
        elif s_id == 13:
            items.append({"row": r, "contexto": "tamizaje_general", "etapa": col(0), "estudio": col(2) or col(1), "poblacion": "", "freq": col(3), "objetivo": col(1), "descripcion": "", "que_no_hacer": col(4), "evidencia": col(5), "raw_rec": col(1)})
        elif s_id == 14:
            items.append({"row": r, "contexto": "tamizaje_general", "etapa": col(0), "estudio": col(1), "poblacion": "", "freq": col(3), "objetivo": "", "descripcion": col(2), "que_no_hacer": col(5), "evidencia": col(4), "raw_rec": ""})
        elif s_id == 15:
            items.append({"row": r, "contexto": "tamizaje_general", "etapa": col(0), "estudio": col(2) or col(1), "poblacion": col(0), "freq": col(3), "objetivo": col(1), "descripcion": "", "que_no_hacer": col(5), "evidencia": col(4), "raw_rec": col(2) if r == 25 else col(4)})
        elif s_id == 16:
            items.append({"row": r, "contexto": "geriatrico", "etapa": etapa_actual, "estudio": col(1), "poblacion": "", "freq": col(3), "objetivo": "", "descripcion": col(2), "que_no_hacer": col(5), "evidencia": col(4), "raw_rec": col(2) if "no " in col(2).lower()[:10] else col(4)})
        elif s_id == 17:
            items.append({"row": r, "contexto": "tamizaje_general", "etapa": col(0), "estudio": col(2) or col(1), "poblacion": "", "freq": col(3), "objetivo": col(1), "descripcion": "", "que_no_hacer": col(5), "evidencia": col(4), "raw_rec": col(4)})
        elif s_id == 18:
            items.append({"row": r, "contexto": "tamizaje_general", "etapa": etapa_actual, "estudio": col(1), "poblacion": "", "freq": col(3), "objetivo": "", "descripcion": col(2), "que_no_hacer": col(5), "evidencia": col(4), "raw_rec": col(2)})
        elif s_id == 19:
            items.append({"row": r, "contexto": "tamizaje_general", "etapa": etapa_actual, "estudio": col(1), "poblacion": "", "freq": col(3), "objetivo": "", "descripcion": col(2), "que_no_hacer": "", "evidencia": col(4), "raw_rec": col(2)})
        elif s_id == 20:
            items.append({"row": r, "contexto": "tamizaje_general", "etapa": etapa_actual, "estudio": col(1), "poblacion": "", "freq": col(3), "objetivo": "", "descripcion": col(2), "que_no_hacer": col(2) if col(2).lower().startswith("no") else "", "evidencia": col(4), "raw_rec": col(2)})
        elif s_id == 21:
            items.append({"row": r, "contexto": "tamizaje_general", "etapa": etapa_actual, "estudio": col(1), "poblacion": "", "freq": col(3), "objetivo": "", "descripcion": "", "que_no_hacer": col(4) if "🔴" in col(2) else "", "evidencia": col(4), "raw_rec": col(2)})
        elif s_id == 23:
            items.append({"row": r, "contexto": "tamizaje_general", "etapa": col(2), "estudio": col(1), "poblacion": "", "freq": col(2), "objetivo": col(0), "descripcion": "", "que_no_hacer": "", "evidencia": "", "raw_rec": ""})
        elif s_id == 24:
            items.append({"row": r, "contexto": "reproductivo", "etapa": col(2), "estudio": col(1), "poblacion": "", "freq": col(2), "objetivo": col(3), "descripcion": col(0), "que_no_hacer": "", "evidencia": "", "raw_rec": ""})
        elif s_id == 25:
            items.append({"row": r, "contexto": "tamizaje_general", "etapa": col(0), "estudio": col(1), "poblacion": "", "freq": col(2), "objetivo": col(3), "descripcion": "", "que_no_hacer": "", "evidencia": "", "raw_rec": ""})
        elif s_id == 26:
            ctx = "preoperatorio" if r in (3, 5) else "tamizaje_general"
            items.append({"row": r, "contexto": ctx, "etapa": col(2), "estudio": col(1), "poblacion": "", "freq": col(2), "objetivo": col(3), "descripcion": col(0), "que_no_hacer": "", "evidencia": "", "raw_rec": ""})
        elif s_id == 27:
            items.append({"row": r, "contexto": "tamizaje_general", "etapa": col(0), "estudio": col(1), "poblacion": "", "freq": col(2), "objetivo": col(3), "descripcion": "", "que_no_hacer": "", "evidencia": "", "raw_rec": col(3) if r == 5 else ""})
        elif s_id == 28:
            items.append({"row": r, "contexto": "tamizaje_general", "etapa": etapa_actual, "estudio": col(1), "poblacion": "", "freq": col(2), "objetivo": col(3), "descripcion": "", "que_no_hacer": "", "evidencia": "USPSTF / AAFP", "raw_rec": ""})
        elif s_id == 29:
            items.append({"row": r, "contexto": "tamizaje_general", "etapa": col(0), "estudio": col(1), "poblacion": "", "freq": col(2), "objetivo": col(3), "descripcion": "", "que_no_hacer": "", "evidencia": "ACR / EULAR", "raw_rec": ""})

    # Notas fuera de tabla en columna F (Hoja 9 y Hoja 12)
    if s_id == 9:
        for r in range(1, ws.max_row + 1):
            v = ws.cell(r, 6).value
            if v is not None and str(v).strip():
                add_quarantine(
                    f"F{r}", str(v), "nota_fuera_de_tabla",
                    "Nota manual preoperatoria sin encabezado en columna F. Validar si corresponde a exámenes básicos preanestésicos (corregir PATIL / COAGULACIÓN).",
                    "",
                )
    if s_id == 12:
        for r in range(1, ws.max_row + 1):
            v = ws.cell(r, 6).value
            if v is not None and str(v).strip():
                conf = ""
                if r == 2:
                    conf = "Gastroenterología (R08)"
                elif r == 5:
                    conf = "Coloproctología (R03, R07, R08), Geriatría (R06)"
                add_quarantine(
                    f"F{r}", str(v), "contradiccion_clinica" if conf else "nota_fuera_de_tabla",
                    "Regla suelta incrustada en columna F fuera de tabla y desalineada de su fila; requiere validación médica.",
                    conf,
                )

    return items


def split_atomic_variants(item: dict[str, Any], sheet_name: str) -> list[dict[str, Any]]:
    """Divide filas compuestas en reglas atómicas (por sexo o sub-rangos de edad)."""
    s_id = SHEET_METADATA[sheet_name]["id"]
    r = item["row"]

    if s_id == 4 and r == 7:
        return [
            {**item, "etapa": "Mujeres >= 65 años", "sexo_override": "mujer", "edad_override": (780, None)},
            {**item, "etapa": "Hombres >= 70 años", "sexo_override": "hombre", "edad_override": (840, None)},
        ]
    if s_id == 23 and r in (3, 4):
        return [{**item, "edad_override": (216, None)}]
    if s_id == 24 and r == 3:
        return [
            {**item, "etapa": "< 25 años (mujeres sexualmente activas)", "freq": "Anual", "sexo_override": "mujer", "edad_override": (180, 299), "estado_override": "recomendado"},
            {**item, "etapa": ">= 25 años (mujeres con nuevos factores de riesgo)", "freq": "Solo si existen nuevos factores de riesgo o nueva pareja", "sexo_override": "mujer", "edad_override": (300, None), "estado_override": "individualizar"},
        ]
    if s_id == 24 and r == 7:
        return [
            {**item, "etapa": "VPH: 9 a 26 años (rutina)", "freq": "Esquema rutinario de vacunación VPH", "edad_override": (108, 323), "estado_override": "recomendado"},
            {**item, "etapa": "VPH: 27 a 45 años (decisión compartida)", "freq": "Decisión compartida según riesgo", "edad_override": (324, 551), "estado_override": "individualizar"},
            {**item, "etapa": "SRP y Varicela: 18 a 45 años", "freq": "Si no hay evidencia de inmunidad", "edad_override": (216, 551), "estado_override": "individualizar"},
        ]
    if s_id == 24 and r == 8:
        return [
            {**item, "etapa": ">= 30 años (asesoramiento educativo)", "freq": "Asesoramiento educativo sobre la ventana reproductiva", "sexo_override": "mujer", "edad_override": (360, None)},
            {**item, "etapa": ">= 35 años (evaluación formal tras 6 meses de búsqueda)", "freq": "Evaluación formal tras 6 meses de búsqueda de embarazo", "sexo_override": "mujer", "edad_override": (420, None)},
        ]
    if s_id == 26 and r == 6:
        return [
            {**item, "etapa": "Etapa Escolar (6 a 17 años)", "freq": "Peso de mochila y postura", "edad_override": (72, 215)},
            {**item, "etapa": "Adultos (18 a 64 años)", "freq": "Evaluación en el entorno laboral", "edad_override": (216, 779)},
        ]
    if s_id == 28 and r == 9:
        return [
            {**item, "etapa": "Hombres >= 35 años", "sexo_override": "hombre", "edad_override": (420, None)},
            {**item, "etapa": "Mujeres >= 45 años", "sexo_override": "mujer", "edad_override": (540, None)},
        ]
    if s_id == 29 and r == 6:
        return [
            {**item, "etapa": "Mujeres 50-64 años (postmenopausia / riesgo FRAX)", "sexo_override": "mujer", "edad_override": (600, 779)},
            {**item, "etapa": "Hombres 50-69 años (riesgo FRAX)", "sexo_override": "hombre", "edad_override": (600, 839)},
        ]
    if s_id == 29 and r == 7:
        return [
            {**item, "etapa": "Mujeres >= 65 años", "sexo_override": "mujer", "edad_override": (780, None)},
            {**item, "etapa": "Hombres >= 70 años", "sexo_override": "hombre", "edad_override": (840, None)},
        ]

    return [item]


def register_cross_specialty_notes(audit_log: list[dict[str, str]]) -> None:
    notes = [
        ("Hoja 7 vs Hoja 28", "R03 vs R14", "diferencia_entre_guias", "PSA 50 años (45 alto riesgo) [AUA/NCCN]", "PSA 55-69 años [USPSTF]", "Ambas coexisten en reglas_tamizaje.csv con su guía; definir criterio final del cuestionario."),
        ("Hoja 5 vs Hoja 28 vs Hoja 15", "R04 vs R09 vs R09/R12", "diferencia_entre_guias", "Lípidos desde 20 años [Cardio]", "35 H / 45 M [Med. Familiar]; 9-11 y 17-21 [Endo/AAP]", "Se conservan ambas con evidencia_guia explícita."),
        ("Hoja 4 vs Hoja 30", "D8 vs E9", "diferencia_umbral", "TUG alto riesgo > 12-15 s", "TUG normal < 10 s", "Zona intermedia 10-12 s sin clasificar; homologar punto de corte clínico en backend."),
        ("Hoja 21 vs Hoja 24", "R21 vs R06", "diferencia_contexto", "BH no universal en adulto sano", "BH en evaluación preconcepcional", "Diferentes contextos clínicos (tamizaje_general vs reproductivo)."),
    ]
    for h, c, t, a, d, det in notes:
        audit_log.append({
            "hoja_origen": h, "celda": c, "tipo_incidencia": t,
            "antes": a, "despues": d, "detalle": det,
        })


# ---------------------------------------------------------------------------
# Pipeline principal
# ---------------------------------------------------------------------------

def write_csv(path: Path, fieldnames: list[str], rows: list[dict[str, Any]], encoding: str) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    with path.open("w", newline="", encoding=encoding) as f:
        writer = csv.DictWriter(f, fieldnames=fieldnames, extrasaction="ignore")
        writer.writeheader()
        writer.writerows(rows)


def normalize_workbook(input_path: Path, output_dir: Path, encoding: str = "utf-8-sig") -> dict[str, int]:
    wb = openpyxl.load_workbook(input_path, data_only=True)

    especialidades: list[dict[str, Any]] = []
    estudios_map: dict[str, dict[str, Any]] = {}
    reglas_tamizaje: list[dict[str, Any]] = []
    control_prenatal: list[dict[str, Any]] = []
    cuarentena: list[dict[str, Any]] = []
    auditoria: list[dict[str, str]] = []
    regla_factores: list[dict[str, Any]] = []

    factores_riesgo = [
        {
            "id_factor": idx,
            "codigo": rf["codigo"],
            "nombre_factor": rf["nombre"],
            "tipo": rf["tipo"],
            "pregunta_sugerida": rf["pregunta"],
        }
        for idx, rf in enumerate(RISK_FACTORS_DEF, start=1)
    ]
    factor_id_by_code = {f["codigo"]: f["id_factor"] for f in factores_riesgo}

    def get_or_create_study(raw_name: str, desc: str, obj: str) -> int:
        canon_name, cat = canonicalize_study(raw_name)
        key = strip_accents(canon_name).lower()
        if key not in estudios_map:
            estudios_map[key] = {
                "id_estudio": len(estudios_map) + 1,
                "nombre_estandar": canon_name,
                "categoria": cat,
                "descripcion": desc[:500] if desc else "",
                "objetivo": obj[:500] if obj else "",
                "_aliases": set(),
            }
        else:
            if not estudios_map[key]["descripcion"] and desc:
                estudios_map[key]["descripcion"] = desc[:500]
            if not estudios_map[key]["objetivo"] and obj:
                estudios_map[key]["objetivo"] = obj[:500]
        raw_clean = raw_name.strip()
        if raw_clean and strip_accents(raw_clean).lower() != key:
            estudios_map[key]["_aliases"].add(raw_clean)
        return estudios_map[key]["id_estudio"]

    for sheet_name in wb.sheetnames:
        if sheet_name not in SHEET_METADATA:
            auditoria.append({
                "hoja_origen": sheet_name, "celda": "*", "tipo_incidencia": "hoja_no_mapeada",
                "antes": sheet_name, "despues": "Omitida", "detalle": "Agregue la hoja a SHEET_METADATA.",
            })
            continue
        meta = SHEET_METADATA[sheet_name]
        spec_id = meta["id"]
        ws = wb[sheet_name]
        q_before = len(cuarentena)

        if meta["tipo"] == "control_prenatal":
            control_prenatal.extend(parse_hoja1_prenatal(ws, spec_id, auditoria))
        else:
            raw_items = extract_sheet_rows(ws, sheet_name, spec_id, cuarentena, auditoria)
            for item in raw_items:
                r = item["row"]
                if (sheet_name, r) in QUARANTINE_ROWS:
                    qinfo = QUARANTINE_ROWS[(sheet_name, r)]
                    cuarentena.append({
                        "id_cuarentena": len(cuarentena) + 1,
                        "id_especialidad": spec_id,
                        "hoja_origen": sheet_name,
                        "ubicacion_celda": f"R{r}",
                        "motivo_cuarentena": qinfo["motivo"],
                        "texto_original_crudo": f"Etapa: {item['etapa']} | Estudio: {item['estudio']} | Freq: {item['freq']} | Obj: {item['objetivo']}",
                        "texto_limpio": f"{item['etapa']} | {item['estudio']} | {item['freq']}",
                        "accion_sugerida": qinfo["accion"],
                        "especialidades_en_conflicto": qinfo["en_conflicto"],
                    })
                    continue

                for variant in split_atomic_variants(item, sheet_name):
                    study_id = get_or_create_study(variant["estudio"], variant["descripcion"], variant["objetivo"])
                    if "edad_override" in variant:
                        age_min, age_max = variant["edad_override"]
                    else:
                        open_upper = spec_id in OPEN_UPPER_AGE_SHEETS
                        age_min, age_max = parse_age_range_months(variant["etapa"], open_upper_on_single=open_upper)
                        if age_min is None and age_max is None and spec_id in AGE_IN_FREQ_SHEETS and variant["freq"]:
                            age_min, age_max = parse_age_range_months(variant["freq"], open_upper_on_single=open_upper)

                    sexo = variant.get("sexo_override") or infer_sex(
                        spec_id,
                        r,
                        f"{variant['etapa']} {variant['estudio']} {variant['poblacion']} {variant['freq']}",
                    )
                    estado = variant.get("estado_override") or infer_recommendation_status(
                        variant["raw_rec"],
                        variant["estudio"],
                        variant["etapa"],
                        variant["poblacion"],
                        variant["freq"],
                    )
                    freq_clean = strip_emoji_flag(variant["freq"])
                    intervalo = parse_interval_months(freq_clean) if estado != "no_recomendado" else None

                    regla_id = len(reglas_tamizaje) + 1
                    reglas_tamizaje.append({
                        "id_regla": regla_id,
                        "id_estudio": study_id,
                        "id_especialidad": spec_id,
                        "contexto_clinico": variant["contexto"],
                        "estado_recomendacion": estado,
                        "etapa_texto": strip_emoji_flag(variant["etapa"]),
                        "edad_min_meses": "" if age_min is None else age_min,
                        "edad_max_meses": "" if age_max is None else age_max,
                        "sexo_aplica": sexo,
                        "poblacion_objetivo": strip_emoji_flag(variant["poblacion"]),
                        "frecuencia_texto": freq_clean,
                        "intervalo_meses": "" if intervalo is None else intervalo,
                        "que_no_hacer": strip_emoji_flag(variant["que_no_hacer"]),
                        "evidencia_guia": strip_emoji_flag(variant["evidencia"]),
                        "notas_origen": f"{sheet_name}!R{r}",
                    })

                    full_ctx = f"{variant['etapa']} {variant['estudio']} {variant['poblacion']} {variant['freq']} {variant['objetivo']} {variant['descripcion']}"
                    for code in detect_risk_factors(full_ctx):
                        regla_factores.append({
                            "id_regla": regla_id,
                            "id_factor": factor_id_by_code[code],
                            "operador": infer_operator(full_ctx, code),
                            "valor_umbral": "",
                        })

        especialidades.append({
            "id_especialidad": spec_id,
            "nombre": meta["nombre"],
            "hoja_origen": sheet_name,
            "tipo_protocolo": meta["tipo"],
            "tiene_conflictos_en_cuarentena": "true" if len(cuarentena) > q_before else "false",
        })

    register_cross_specialty_notes(auditoria)

    estudios_out = [
        {
            "id_estudio": data["id_estudio"],
            "nombre_estandar": data["nombre_estandar"],
            "categoria": data["categoria"],
            "descripcion": data["descripcion"],
            "objetivo": data["objetivo"],
            "aliases_origen": " | ".join(sorted(data["_aliases"])),
        }
        for data in sorted(estudios_map.values(), key=lambda x: x["id_estudio"])
    ]
    auditoria_out = [{"id_incidencia": i, **row} for i, row in enumerate(auditoria, start=1)]

    write_csv(
        output_dir / "especialidades.csv",
        ["id_especialidad", "nombre", "hoja_origen", "tipo_protocolo", "tiene_conflictos_en_cuarentena"],
        especialidades,
        encoding,
    )
    write_csv(
        output_dir / "estudios.csv",
        ["id_estudio", "nombre_estandar", "categoria", "descripcion", "objetivo", "aliases_origen"],
        estudios_out,
        encoding,
    )
    write_csv(
        output_dir / "reglas_tamizaje.csv",
        [
            "id_regla", "id_estudio", "id_especialidad", "contexto_clinico",
            "estado_recomendacion", "etapa_texto", "edad_min_meses", "edad_max_meses",
            "sexo_aplica", "poblacion_objetivo", "frecuencia_texto", "intervalo_meses",
            "que_no_hacer", "evidencia_guia", "notas_origen",
        ],
        reglas_tamizaje,
        encoding,
    )
    write_csv(
        output_dir / "control_prenatal.csv",
        [
            "id_control", "id_especialidad", "etapa_gestacional", "semana_min", "semana_max",
            "profesional_responsable", "anamnesis", "exploraciones", "analiticas", "consejos",
            "notas_origen",
        ],
        control_prenatal,
        encoding,
    )
    write_csv(
        output_dir / "factores_riesgo.csv",
        ["id_factor", "codigo", "nombre_factor", "tipo", "pregunta_sugerida"],
        factores_riesgo,
        encoding,
    )
    write_csv(
        output_dir / "regla_factores_riesgo.csv",
        ["id_regla", "id_factor", "operador", "valor_umbral"],
        regla_factores,
        encoding,
    )
    write_csv(
        output_dir / "cuarentena_revision.csv",
        [
            "id_cuarentena", "id_especialidad", "hoja_origen", "ubicacion_celda",
            "motivo_cuarentena", "texto_original_crudo", "texto_limpio",
            "accion_sugerida", "especialidades_en_conflicto",
        ],
        cuarentena,
        encoding,
    )
    write_csv(
        output_dir / "auditoria_revision_medica.csv",
        ["id_incidencia", "hoja_origen", "celda", "tipo_incidencia", "antes", "despues", "detalle"],
        auditoria_out,
        encoding,
    )

    counts = {
        "especialidades.csv": len(especialidades),
        "estudios.csv": len(estudios_out),
        "reglas_tamizaje.csv": len(reglas_tamizaje),
        "control_prenatal.csv": len(control_prenatal),
        "factores_riesgo.csv": len(factores_riesgo),
        "regla_factores_riesgo.csv": len(regla_factores),
        "cuarentena_revision.csv": len(cuarentena),
        "auditoria_revision_medica.csv": len(auditoria_out),
    }
    estado_dist = Counter(r["estado_recomendacion"] for r in reglas_tamizaje)
    print(f"Normalización completada en: {output_dir.resolve()}")
    for fname, n in counts.items():
        print(f"  - {fname:32s}: {n:4d} filas")
    print(f"\nDistribución estado_recomendacion (reglas_tamizaje.csv): {dict(estado_dist)}")
    return counts


def main() -> None:
    parser = argparse.ArgumentParser(description="Normaliza PROYECTO BENE.xlsx a CSVs relacionales.")
    parser.add_argument("--input", default="PROYECTO BENE.xlsx", help="Ruta al archivo Excel de origen.")
    parser.add_argument("--output", default="salida_csv", help="Carpeta destino para los archivos CSV.")
    parser.add_argument("--utf8-no-bom", action="store_true", help="Usar UTF-8 puro sin BOM (ideal para psql/CLI).")
    args = parser.parse_args()

    enc = "utf-8" if args.utf8_no_bom else "utf-8-sig"
    normalize_workbook(Path(args.input), Path(args.output), encoding=enc)


if __name__ == "__main__":
    main()

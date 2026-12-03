from __future__ import annotations

# Turismo Violeta, visualizador del screening V21.
# Notas de mantenimiento (comentarios para que Streamlit no los muestre).
# Archivo principal autónomo: streamlit run app.py
# Dependencias (las mismas del visualizador original):
#     streamlit>=1.50,<2 pandas>=2.2,<4
#     plotly>=5.24,<8 openpyxl>=3.1,<4
# Secrets existentes: KOBO_DATA_URL, KOBO_TOKEN, ADMIN_PASSWORD.
# KOBO_DATA_URL es opcional: la fuente predeterminada es la exportación TURISMO existente; debe incluir las nuevas variables V21.
# La URL de la antigua exportación facilitada en esta revisión se migra a TURISMO.
# Otros opcionales: COMPANY_COLUMN, ACCESS_CODE_COLUMN, PROVINCE_COLUMN, KOBO_FORM_URL.
# BITACORA_MODULO_1_URL ... BITACORA_MODULO_6_URL: enlaces institucionales definitivos.
# La exportación TURISMO debe incluir nombres XML, nuevas respuestas y cálculos sc_*.
# No incluir credenciales en este archivo. ADMIN_PASSWORD no tiene valor por defecto.
#
# La lógica analítica usa la biblioteca estándar y puede importarse sin Streamlit.
# Los registros anteriores no se convierten al modelo V21. El cálculo se reconstruye
# desde las respuestas, se contrasta con sc_* y se muestra la calidad por separado.

import csv
import hashlib
import hmac
import html
import io
import json
import math
import re
import unicodedata
from collections import Counter
from datetime import datetime, timedelta, timezone
from typing import Any, Iterable, Mapping
from urllib.parse import urljoin, urlsplit
from urllib.request import Request, urlopen
from zoneinfo import ZoneInfo

APP_VERSION = 'V24.2 · KOBO V21 · 91 puntos'
MODEL_VERSION = 'TV_SCREENING_20261201_V21_91'
DASHBOARD_URL = 'https://dashboard-turismo-violeta.streamlit.app/'
SCREENING_SPEC = {'dimensions': [{'id': 1, 'title': 'Gobernanza, compromiso institucional y liderazgo', 'weight': 12},
                {'id': 2, 'title': 'Corresponsabilidad de los cuidados y bienestar', 'weight': 16},
                {'id': 3, 'title': 'Cadena de valor, proveedores, comunidades y territorio', 'weight': 15},
                {'id': 4, 'title': 'Experiencias turísticas con enfoque de igualdad de género', 'weight': 12},
                {'id': 5,
                 'title': 'Prevención y respuesta frente a la violencia basada en género, el acoso y la '
                          'discriminación',
                 'weight': 16},
                {'id': 6, 'title': 'Igualdad laboral, desarrollo profesional y trabajo digno', 'weight': 20}],
 'questions': [{'num': 1,
                'name': 'weps_31',
                'dim': 1,
                'dimension': 'Gobernanza, compromiso institucional y liderazgo',
                'weight': 3,
                'question': '¿La empresa u organización turística cuenta con un plan de igualdad de género '
                            'vigente?',
                'help': 'Responda Sí únicamente si cuenta con un plan de igualdad de género vigente.',
                'positive': 'Cuenta con un plan de igualdad de género vigente.',
                'action': 'Elaborar y poner en marcha un plan de igualdad de género con objetivos, acciones, '
                          'responsables y plazos.',
                'wep': 1,
                'secondary': '',
                'objective': 'O03, gobernanza',
                'limit': 'Esta respuesta no certifica el cumplimiento de la normativa ni mide el impacto.',
                'gate': '',
                'gates_any': [],
                'activity_gate': '',
                'critical': False,
                'source_item': 'P1'},
               {'num': 2,
                'name': 'weps_06',
                'dim': 1,
                'dimension': 'Gobernanza, compromiso institucional y liderazgo',
                'weight': 3,
                'question': '¿La empresa u organización turística ha designado una instancia responsable (Comité '
                            'de Género u otra) o punto focal, con funciones definidas para implementar acciones '
                            'de igualdad de género?',
                'help': 'Puede tratarse de un Comité de Género, otra instancia o un punto focal. Responder Sí si '
                        'se ha designado y tiene funciones definidas para implementar acciones de igualdad de '
                        'género.',
                'positive': 'Cuenta con una persona o equipo responsable de las acciones de igualdad, con '
                            'funciones definidas.',
                'action': 'Designar una persona o equipo responsable de las acciones de igualdad y definir sus '
                          'funciones.',
                'wep': 1,
                'secondary': '',
                'objective': 'O03, gobernanza',
                'limit': 'Esta respuesta no certifica el cumplimiento de la normativa ni mide el impacto.',
                'gate': '',
                'gates_any': [],
                'activity_gate': '',
                'critical': False,
                'source_item': 'P2'},
               {'num': 3,
                'name': 'weps_05',
                'dim': 1,
                'dimension': 'Gobernanza, compromiso institucional y liderazgo',
                'weight': 3,
                'question': '¿Las empresas u organizaciones aplican medidas concretas para aumentar la '
                            'participación de las mujeres en cargos de liderazgo, administración o de toma de '
                            'decisiones o áreas donde participan mayoritariamente los hombres en el sector '
                            'turístico?',
                'help': 'Considerar medidas concretas en liderazgo, administración, decisiones o áreas del sector '
                        'turístico donde participan mayoritariamente los hombres.',
                'positive': 'Aplica medidas para aumentar la participación de las mujeres en puestos de '
                            'liderazgo, administración, decisión y áreas con predominio masculino.',
                'action': 'Identificar las barreras que limitan la participación de las mujeres y poner en marcha '
                          'medidas para ampliar sus oportunidades en puestos de liderazgo, administración, '
                          'decisión y áreas con predominio masculino.',
                'wep': 1,
                'secondary': '4',
                'objective': 'O01/O02, liderazgo',
                'limit': 'Esta respuesta no certifica el cumplimiento de la normativa ni mide el impacto.',
                'gate': 'emplea_personal',
                'gates_any': [],
                'activity_gate': '',
                'critical': False,
                'source_item': 'P3'},
               {'num': 4,
                'name': 'weps_28',
                'dim': 1,
                'dimension': 'Gobernanza, compromiso institucional y liderazgo',
                'weight': 2,
                'question': '¿La empresa monitorea y sistematiza las acciones del Plan de Igualdad, revisa al '
                            'menos anualmente sus avances y adopta decisiones o ajustes con base en los '
                            'resultados?',
                'help': 'Si la empresa no cuenta con un plan de igualdad de género vigente, responda No.',
                'positive': 'Da seguimiento a las acciones del plan de igualdad, revisa sus avances al menos una '
                            'vez al año y realiza ajustes cuando es necesario.',
                'action': 'Establecer un seguimiento de las acciones del plan, registrar los resultados y revisar '
                          'sus avances al menos una vez al año para decidir mejoras.',
                'wep': 7,
                'secondary': '',
                'objective': 'O12, seguimiento',
                'limit': 'Esta respuesta no certifica el cumplimiento de la normativa ni mide el impacto.',
                'gate': '',
                'gates_any': [],
                'activity_gate': '',
                'critical': False,
                'source_item': 'P4'},
               {'num': 5,
                'name': 'weps_30',
                'dim': 1,
                'dimension': 'Gobernanza, compromiso institucional y liderazgo',
                'weight': 1,
                'question': '¿La empresa u organización comunica sus acciones y avances en igualdad de género '
                            'mediante documentos de respaldo?',
                'help': '',
                'positive': 'Comunica sus acciones y avances en igualdad de género con documentos de respaldo.',
                'action': 'Registrar las acciones y avances en igualdad de género, reunir los documentos que los '
                          'respalden y darlos a conocer.',
                'wep': 7,
                'secondary': '',
                'objective': 'O13, comunicación de avances',
                'limit': 'Esta respuesta no certifica el cumplimiento de la normativa ni mide el impacto.',
                'gate': '',
                'gates_any': [],
                'activity_gate': '',
                'critical': False,
                'source_item': 'P5'},
               {'num': 6,
                'name': 'weps_33',
                'dim': 2,
                'dimension': 'Corresponsabilidad de los cuidados y bienestar',
                'weight': 2,
                'question': '¿La empresa u organización identifica anualmente las necesidades de cuidado y '
                            'conciliación de su personal, considerando niñas y niños, adultos mayores, personas '
                            'con discapacidad y personas con movilidad reducida?',
                'help': 'Considerar una identificación realizada durante los últimos doce meses e incluir niñas y '
                        'niños, adultos mayores, personas con discapacidad y personas con movilidad reducida.',
                'positive': 'Identifica cada año las necesidades de cuidado y conciliación de su personal.',
                'action': 'Consultar al personal cada año sobre sus necesidades de cuidado y conciliación, '
                          'incluidas las de quienes cuidan a niñas, niños, personas mayores o personas con '
                          'discapacidad o movilidad reducida.',
                'wep': 2,
                'secondary': '',
                'objective': 'Cuidados y conciliación',
                'limit': 'Esta respuesta no certifica el cumplimiento de la normativa ni mide el impacto.',
                'gate': 'emplea_personal',
                'gates_any': [],
                'activity_gate': '',
                'critical': False,
                'source_item': 'P6'},
               {'num': 7,
                'name': 'weps_07',
                'dim': 2,
                'dimension': 'Corresponsabilidad de los cuidados y bienestar',
                'weight': 4,
                'question': '¿La empresa u organización turística cumple con los derechos de maternidad, '
                            'paternidad, lactancia y los permisos de cuidado, incluidos los servicios de cuidado '
                            'infantil y los espacios de lactancia que le correspondan según su régimen laboral y '
                            'sus obligaciones?',
                'help': 'Responda Sí únicamente si cumple todos los derechos y servicios de cuidado que le '
                        'corresponden según su régimen laboral y obligaciones. No se exigen las mismas '
                        'instalaciones a todas las organizaciones.',
                'positive': 'Cumple los derechos, permisos y servicios de maternidad, paternidad, lactancia y '
                            'cuidado que le corresponden.',
                'action': 'Identificar los derechos, permisos, servicios de cuidado infantil y espacios de '
                          'lactancia que corresponden a la empresa y garantizar aquellos que aún no cumple.',
                'wep': 2,
                'secondary': '',
                'objective': 'Cuidados y conciliación',
                'limit': 'Esta respuesta no certifica el cumplimiento de la normativa ni mide el impacto.',
                'gate': 'emplea_personal',
                'gates_any': [],
                'activity_gate': '',
                'critical': False,
                'source_item': 'P7'},
               {'num': 8,
                'name': 'weps_08',
                'dim': 2,
                'dimension': 'Corresponsabilidad de los cuidados y bienestar',
                'weight': 3,
                'question': '¿La empresa u organización aplica medidas de organización del trabajo que facilitan '
                            'la conciliación y los cuidados, como flexibilidad horaria, permisos, adaptación de '
                            'turnos, teletrabajo o retorno progresivo?',
                'help': 'Considerar medidas disponibles de organización del trabajo, como flexibilidad horaria, '
                        'permisos, adaptación de turnos o retorno progresivo. No se exige que todas las '
                        'modalidades sean viables.',
                'positive': 'Aplica medidas de organización del trabajo que facilitan la conciliación y los '
                            'cuidados.',
                'action': 'Poner en marcha medidas que faciliten la conciliación y el cuidado, como horarios '
                          'flexibles, permisos o adaptación de turnos, según las necesidades del personal.',
                'wep': 2,
                'secondary': '',
                'objective': 'Cuidados y conciliación',
                'limit': 'Esta respuesta no certifica el cumplimiento de la normativa ni mide el impacto.',
                'gate': 'emplea_personal',
                'gates_any': [],
                'activity_gate': '',
                'critical': False,
                'source_item': 'P8'},
               {'num': 9,
                'name': 'weps_35',
                'dim': 2,
                'dimension': 'Corresponsabilidad de los cuidados y bienestar',
                'weight': 2,
                'question': '¿La empresa u organización registra la aplicación de las acciones, medidas, y/o '
                            'estrategias de cuidado que han sido requeridas por hombres y mujeres?',
                'help': 'Considerar registros de medidas solicitadas y efectivamente aplicadas, reconociendo los '
                        'requerimientos de mujeres y hombres. Su comunicación se pregunta por separado.',
                'positive': 'Registra las medidas de cuidado solicitadas y aplicadas a mujeres y hombres.',
                'action': 'Establecer un registro de las medidas de cuidado solicitadas y utilizadas por el '
                          'personal, distinguiendo las de mujeres y hombres.',
                'wep': 2,
                'secondary': '',
                'objective': 'Cuidados y conciliación',
                'limit': 'Esta respuesta no certifica el cumplimiento de la normativa ni mide el impacto.',
                'gate': 'emplea_personal',
                'gates_any': [],
                'activity_gate': '',
                'critical': False,
                'source_item': 'P10a'},
               {'num': 10,
                'name': 'tv_cuidados_comunicacion',
                'dim': 2,
                'dimension': 'Corresponsabilidad de los cuidados y bienestar',
                'weight': 1,
                'question': '¿La empresa u organización comunica las acciones, medidas o estrategias de cuidado '
                            'aplicadas?',
                'help': 'Responder sobre la comunicación de las acciones, medidas o estrategias de cuidado '
                        'aplicadas. La existencia del registro no sustituye esta comunicación.',
                'positive': 'Da a conocer al personal las medidas de cuidado que aplica.',
                'action': 'Informar al personal sobre las medidas de cuidado que se ofrecen y cómo acceder a '
                          'ellas.',
                'wep': 2,
                'secondary': '',
                'objective': 'Cuidados y conciliación',
                'limit': 'Esta respuesta no certifica el cumplimiento de la normativa ni mide el impacto.',
                'gate': 'emplea_personal',
                'gates_any': [],
                'activity_gate': '',
                'critical': False,
                'source_item': 'P10b'},
               {'num': 11,
                'name': 'tv_cuidados_visitantes',
                'dim': 2,
                'dimension': 'Corresponsabilidad de los cuidados y bienestar',
                'weight': 3,
                'question': '¿La empresa u organización turística ofrece apoyos para facilitar la participación '
                            'de quienes visitan sus instalaciones o realizan sus actividades en compañía de '
                            'niñas, niños u otras personas que requieren cuidados?',
                'help': '',
                'positive': 'Ofrece apoyos de cuidado a las personas visitantes que los necesitan.',
                'action': 'Identificar las necesidades de cuidado de las personas visitantes y ofrecer apoyos, '
                          'como pausas, ajustes de horarios o espacios de descanso, según la actividad turística.',
                'wep': 2,
                'secondary': '3, 6',
                'objective': 'Cuidados en la experiencia turística',
                'limit': 'Esta respuesta no certifica el cumplimiento de la normativa ni mide el impacto.',
                'gate': 'atiende_turistas',
                'gates_any': [],
                'activity_gate': '',
                'critical': False,
                'source_item': 'P11'},
               {'num': 12,
                'name': 'tv_cuidados_visitantes_informacion',
                'dim': 2,
                'dimension': 'Corresponsabilidad de los cuidados y bienestar',
                'weight': 1,
                'question': '¿La empresa u organización turística informa a las personas visitantes, antes de '
                            'reservar o participar, sobre los apoyos de cuidado disponibles y las condiciones de '
                            'la actividad que deben tener en cuenta para organizar los cuidados?',
                'help': '',
                'positive': 'Informa a visitantes antes de reservar o participar sobre los apoyos y las '
                            'condiciones para organizar sus cuidados.',
                'action': 'Informar a visitantes, antes de reservar o participar, sobre los apoyos de cuidado '
                          'disponibles y las condiciones de la actividad.',
                'wep': 2,
                'secondary': '3, 6',
                'objective': 'Información sobre cuidados a visitantes',
                'limit': 'Esta respuesta no certifica el cumplimiento de la normativa ni mide el impacto.',
                'gate': 'atiende_turistas',
                'gates_any': [],
                'activity_gate': '',
                'critical': False,
                'source_item': 'P12'},
               {'num': 13,
                'name': 'weps_39',
                'dim': 3,
                'dimension': 'Cadena de valor, proveedores, comunidades y territorio',
                'weight': 3,
                'question': '¿La empresa u organización implementa medidas para priorizar o facilitar la '
                            'participación de empresas y/o emprendimientos liderados por mujeres, organizaciones '
                            'comunitarias y proveedores locales en su cadena de valor?',
                'help': 'Considerar medidas para priorizar o facilitar la participación de negocios liderados por '
                        'mujeres, organizaciones comunitarias y proveedores locales, según los vínculos '
                        'existentes.',
                'positive': 'Aplica medidas que facilitan la participación de negocios liderados por mujeres, '
                            'organizaciones comunitarias y proveedores locales.',
                'action': 'Establecer y aplicar medidas que faciliten la participación de emprendimientos '
                          'liderados por mujeres, organizaciones comunitarias y proveedores locales en las '
                          'compras y servicios.',
                'wep': 5,
                'secondary': '6',
                'objective': 'O09, compras y proveedores',
                'limit': 'Esta respuesta no certifica el cumplimiento de la normativa ni mide el impacto.',
                'gate': '',
                'gates_any': ['tiene_proveedores', 'vinculo_comunidad'],
                'activity_gate': '',
                'critical': False,
                'source_item': 'P13'},
               {'num': 14,
                'name': 'weps_24',
                'dim': 3,
                'dimension': 'Cadena de valor, proveedores, comunidades y territorio',
                'weight': 3,
                'question': '¿La empresa u organización turística incorpora criterios y compromisos de igualdad '
                            'de género y prevención de violencia y/o acoso en la selección y vinculación con '
                            'proveedores?',
                'help': 'Valorar los criterios y compromisos utilizados en la selección y vinculación con '
                        'proveedores. La actuación ante situaciones de violencia, acoso, abuso o discriminación '
                        'se registra en la siguiente pregunta.',
                'positive': 'Incluye criterios de igualdad y prevención de violencia y acoso al seleccionar y '
                            'trabajar con proveedores.',
                'action': 'Incorporar criterios y compromisos de igualdad de género y prevención de violencia y '
                          'acoso al seleccionar y trabajar con proveedores.',
                'wep': 5,
                'secondary': '',
                'objective': 'O09, compras y proveedores',
                'limit': 'Esta respuesta no certifica el cumplimiento de la normativa ni mide el impacto.',
                'gate': 'tiene_proveedores',
                'gates_any': [],
                'activity_gate': '',
                'critical': False,
                'source_item': 'P14a'},
               {'num': 15,
                'name': 'tv_proveedores_respuesta_vbg',
                'dim': 3,
                'dimension': 'Cadena de valor, proveedores, comunidades y territorio',
                'weight': 0,
                'question': '¿La empresa u organización cuenta con procedimiento de actuación ante situaciones de '
                            'violencia de género, acoso, abuso o discriminación?',
                'help': 'Esta pregunta permite conocer si existe un procedimiento general. No añade puntos porque '
                        'el protocolo escrito se valora en la dimensión 5.',
                'positive': 'Cuenta con un procedimiento para actuar ante violencia de género, acoso, abuso o '
                            'discriminación.',
                'action': 'Al elaborar el protocolo de la dimensión 5, incluir los pasos para actuar ante '
                          'violencia de género, acoso, abuso o discriminación también en la relación con '
                          'proveedores.',
                'wep': 5,
                'secondary': '3',
                'objective': 'O09, vinculación con proveedores; aporte a O05 en respuesta a incidentes',
                'limit': 'Información complementaria: no suma puntos.',
                'gate': 'tiene_proveedores',
                'gates_any': [],
                'activity_gate': '',
                'critical': False,
                'source_item': 'P14b'},
               {'num': 16,
                'name': 'weps_21',
                'dim': 3,
                'dimension': 'Cadena de valor, proveedores, comunidades y territorio',
                'weight': 3,
                'question': '¿La empresa u organización implementa acciones para fortalecer las capacidades de '
                            'sus proveedores locales (grupos de mujeres) en su cadena de valor?',
                'help': 'Responder sobre acciones realizadas para fortalecer capacidades de proveedores locales '
                        'conformados por grupos de mujeres, dentro de la cadena de valor.',
                'positive': 'Realiza acciones para fortalecer las capacidades de grupos de mujeres proveedoras '
                            'locales.',
                'action': 'Consultar a los grupos de mujeres proveedoras locales sobre sus necesidades y '
                          'organizar actividades de formación o apoyo que fortalezcan sus capacidades.',
                'wep': 4,
                'secondary': '5',
                'objective': 'O06, formación de proveedoras',
                'limit': 'Esta respuesta no certifica el cumplimiento de la normativa ni mide el impacto.',
                'gate': 'tiene_proveedores',
                'gates_any': [],
                'activity_gate': '',
                'critical': False,
                'source_item': 'P15'},
               {'num': 17,
                'name': 'weps_26',
                'dim': 3,
                'dimension': 'Cadena de valor, proveedores, comunidades y territorio',
                'weight': 3,
                'question': '¿La empresa u organización turística establece y cumple condiciones claras de '
                            'remuneración y pago con sus proveedores y comunidades, reconociendo el aporte de las '
                            'mujeres en los servicios prestados?',
                'help': 'Responder sobre condiciones claras de remuneración y pago establecidas y cumplidas, '
                        'reconociendo el aporte de las mujeres en los servicios prestados.',
                'positive': 'Establece y cumple condiciones claras de pago con proveedores y comunidades, '
                            'reconociendo el aporte de las mujeres.',
                'action': 'Acordar condiciones claras de remuneración y pago con proveedores y comunidades, '
                          'reconocer el trabajo de las mujeres y garantizar el cumplimiento de los acuerdos.',
                'wep': 6,
                'secondary': '',
                'objective': 'O10, pagos y vínculo comunitario',
                'limit': 'Esta respuesta no certifica el cumplimiento de la normativa ni mide el impacto.',
                'gate': '',
                'gates_any': ['tiene_proveedores', 'vinculo_comunidad'],
                'activity_gate': '',
                'critical': False,
                'source_item': 'P16'},
               {'num': 18,
                'name': 'weps_27',
                'dim': 3,
                'dimension': 'Cadena de valor, proveedores, comunidades y territorio',
                'weight': 3,
                'question': 'La empresa u organización turística acuerda la difusión de los saberes ancestrales '
                            'de mujeres vinculados con la conservación y el patrimonio cultural, uso de '
                            'conocimientos, imágenes y/o expresiones culturales.',
                'help': 'Considerar acuerdos sobre difusión de saberes ancestrales de mujeres vinculados con '
                        'conservación y patrimonio, y sobre el uso de conocimientos, imágenes o expresiones '
                        'culturales.',
                'positive': 'Acuerda con las mujeres involucradas la difusión de sus saberes y el uso de '
                            'conocimientos, imágenes y expresiones culturales.',
                'action': 'Acordar con las mujeres involucradas cómo se difundirán sus saberes y cómo se '
                          'utilizarán sus conocimientos, imágenes y expresiones culturales.',
                'wep': 6,
                'secondary': '',
                'objective': 'O11, saberes y patrimonio',
                'limit': 'Esta respuesta no certifica el cumplimiento de la normativa ni mide el impacto.',
                'gate': 'vinculo_comunidad',
                'gates_any': [],
                'activity_gate': '',
                'critical': False,
                'source_item': 'P17'},
               {'num': 19,
                'name': 'weps_36',
                'dim': 4,
                'dimension': 'Experiencias turísticas con enfoque de igualdad de género',
                'weight': 4,
                'question': '¿La empresa u organización turística aplica medidas para que mujeres y hombres que '
                            'utilizan y/o visitan sus servicios tengan las mismas oportunidades de participar en '
                            'las actividades de la experiencia turística?',
                'help': '',
                'positive': 'Aplica medidas para que mujeres y hombres tengan las mismas oportunidades de '
                            'participar en las actividades turísticas.',
                'action': 'Identificar qué dificulta la participación de mujeres u hombres en las actividades '
                          'turísticas y aplicar medidas que garanticen las mismas oportunidades.',
                'wep': 3,
                'secondary': '6',
                'objective': 'O04, igualdad de participación en la experiencia turística',
                'limit': 'Esta respuesta no certifica el cumplimiento de la normativa ni mide el impacto.',
                'gate': 'atiende_turistas',
                'gates_any': [],
                'activity_gate': '',
                'critical': False,
                'source_item': 'P18'},
               {'num': 20,
                'name': 'weps_37',
                'dim': 4,
                'dimension': 'Experiencias turísticas con enfoque de igualdad de género',
                'weight': 2,
                'question': '¿La empresa u organización turística informa a sus visitantes sobre códigos de '
                            'conducta que promueven la igualdad y la no discriminación durante la experiencia '
                            'turística?',
                'help': '',
                'positive': 'Informa a visitantes sobre códigos de conducta que promueven la igualdad y la no '
                            'discriminación.',
                'action': 'Definir pautas de conducta que promuevan la igualdad y la no discriminación, si aún no '
                          'existen, y darlas a conocer a las personas visitantes.',
                'wep': 3,
                'secondary': '6',
                'objective': 'O04/O05, códigos de conducta',
                'limit': 'Esta respuesta no certifica el cumplimiento de la normativa ni mide el impacto.',
                'gate': 'atiende_turistas',
                'gates_any': [],
                'activity_gate': '',
                'critical': False,
                'source_item': 'P19'},
               {'num': 21,
                'name': 'weps_38',
                'dim': 4,
                'dimension': 'Experiencias turísticas con enfoque de igualdad de género',
                'weight': 1,
                'question': '¿La empresa u organización turística recoge la opinión de sus visitantes, de manera '
                            'desagregada entre hombres y mujeres, para conocer su percepción sobre el acceso y '
                            'disfrute de los servicios?',
                'help': '',
                'positive': 'Recoge las opiniones de visitantes, diferenciando las respuestas de mujeres y '
                            'hombres.',
                'action': 'Recoger las opiniones de visitantes sobre el acceso y disfrute de los servicios, '
                          'distinguiendo las respuestas de mujeres y hombres.',
                'wep': 3,
                'secondary': '7',
                'objective': 'Consulta a visitantes',
                'limit': 'Esta respuesta no certifica el cumplimiento de la normativa ni mide el impacto.',
                'gate': 'atiende_turistas',
                'gates_any': [],
                'activity_gate': '',
                'critical': False,
                'source_item': 'P20a'},
               {'num': 22,
                'name': 'tv_opiniones_mejoras',
                'dim': 4,
                'dimension': 'Experiencias turísticas con enfoque de igualdad de género',
                'weight': 1,
                'question': '¿La empresa u organización turística utiliza las opiniones de sus visitantes para '
                            'incorporar mejoras que promuevan la igualdad de género y la no discriminación en la '
                            'experiencia turística?',
                'help': '',
                'positive': 'Utiliza las opiniones de visitantes para introducir mejoras de igualdad y no '
                            'discriminación.',
                'action': 'Utilizar las opiniones de visitantes para definir y poner en marcha mejoras que '
                          'favorezcan la igualdad de género y la no discriminación.',
                'wep': 3,
                'secondary': '7',
                'objective': 'Mejora de la experiencia turística',
                'limit': 'Esta respuesta no certifica el cumplimiento de la normativa ni mide el impacto.',
                'gate': 'atiende_turistas',
                'gates_any': [],
                'activity_gate': '',
                'critical': False,
                'source_item': 'P20b'},
               {'num': 23,
                'name': 'weps_23',
                'dim': 4,
                'dimension': 'Experiencias turísticas con enfoque de igualdad de género',
                'weight': 2,
                'question': '¿La experiencia turística reconoce, rescata y da a conocer los aportes y saberes de '
                            'las mujeres en la historia y en la cultura local durante las actividades?',
                'help': '',
                'positive': 'Reconoce y da a conocer los aportes y saberes de las mujeres en la historia y '
                            'cultura local durante las actividades turísticas.',
                'action': 'Incorporar a las actividades turísticas los aportes y saberes de las mujeres en la '
                          'historia y la cultura local, y darlos a conocer a visitantes.',
                'wep': 6,
                'secondary': '5',
                'objective': 'O11, saberes y patrimonio',
                'limit': 'Esta respuesta no certifica el cumplimiento de la normativa ni mide el impacto.',
                'gate': 'atiende_turistas',
                'gates_any': [],
                'activity_gate': '',
                'critical': False,
                'source_item': 'P21'},
               {'num': 24,
                'name': 'weps_22',
                'dim': 4,
                'dimension': 'Experiencias turísticas con enfoque de igualdad de género',
                'weight': 2,
                'question': '¿La empresa u organización turística cuenta con lineamientos para asegurar el uso de '
                            'lenguaje, imágenes y mensajes libres de estereotipos y de discriminación contra las '
                            'mujeres para presentar y desarrollar sus experiencias turísticas?',
                'help': '',
                'positive': 'Cuenta con pautas para usar lenguaje, imágenes y mensajes libres de estereotipos y '
                            'discriminación contra las mujeres.',
                'action': 'Establecer pautas para utilizar lenguaje, imágenes y mensajes libres de estereotipos y '
                          'discriminación contra las mujeres en la presentación y desarrollo de las experiencias '
                          'turísticas.',
                'wep': 5,
                'secondary': '7',
                'objective': 'O08, comunicación y marketing',
                'limit': 'Esta respuesta no certifica el cumplimiento de la normativa ni mide el impacto.',
                'gate': '',
                'gates_any': [],
                'activity_gate': '',
                'critical': False,
                'source_item': 'P22'},
               {'num': 25,
                'name': 'weps_09',
                'dim': 5,
                'dimension': 'Prevención y respuesta frente a la violencia basada en género, el acoso y la '
                             'discriminación',
                'weight': 1,
                'question': '¿La empresa u organización cuenta con una política o declaración vigente de cero '
                            'tolerancia frente a la violencia basada en género, el acoso laboral?',
                'help': '',
                'positive': 'Cuenta con una política o declaración vigente de cero tolerancia frente a la '
                            'violencia basada en género y el acoso laboral.',
                'action': 'Elaborar o adoptar una política de cero tolerancia frente a la violencia basada en '
                          'género y el acoso laboral, y establecer el compromiso de cumplirla.',
                'wep': 3,
                'secondary': '2',
                'objective': 'O05, prevención de violencia',
                'limit': 'Esta respuesta no certifica el cumplimiento de la normativa ni mide el impacto.',
                'gate': '',
                'gates_any': [],
                'activity_gate': '',
                'critical': True,
                'source_item': 'P23a'},
               {'num': 26,
                'name': 'tv_politica_aprobada_difundida',
                'dim': 5,
                'dimension': 'Prevención y respuesta frente a la violencia basada en género, el acoso y la '
                             'discriminación',
                'weight': 1,
                'question': '¿La política ha sido aprobada y difundida?',
                'help': 'Responda Sí si la política ya fue aprobada y se ha dado a conocer a quienes deben '
                        'aplicarla.',
                'positive': 'Ha aprobado y dado a conocer la política de cero tolerancia.',
                'action': 'Gestionar la aprobación de la política de cero tolerancia y darla a conocer a las '
                          'personas que deben aplicarla.',
                'wep': 3,
                'secondary': '',
                'objective': 'O05, prevención de violencia',
                'limit': 'Esta respuesta no certifica el cumplimiento de la normativa ni mide el impacto.',
                'gate': '',
                'gates_any': [],
                'activity_gate': '',
                'critical': False,
                'source_item': 'P23b'},
               {'num': 27,
                'name': 'weps_12',
                'dim': 5,
                'dimension': 'Prevención y respuesta frente a la violencia basada en género, el acoso y la '
                             'discriminación',
                'weight': 3,
                'question': '¿La empresa u organización dispone de un protocolo o procedimiento escrito para '
                            'prevenir y actuar frente a violencia basada en género, acoso laboral, acoso sexual y '
                            'discriminación en el sector turismo?',
                'help': '',
                'positive': 'Cuenta con un protocolo o procedimiento escrito para prevenir y atender la '
                            'violencia, el acoso y la discriminación.',
                'action': 'Elaborar y poner en marcha un protocolo escrito para prevenir y atender la violencia '
                          'de género, el acoso laboral y sexual y la discriminación, con pasos y responsables '
                          'claros.',
                'wep': 3,
                'secondary': '',
                'objective': 'O05, prevención y respuesta',
                'limit': 'Esta respuesta no certifica el cumplimiento de la normativa ni mide el impacto.',
                'gate': '',
                'gates_any': [],
                'activity_gate': '',
                'critical': True,
                'source_item': 'P24'},
               {'num': 28,
                'name': 'weps_15',
                'dim': 5,
                'dimension': 'Prevención y respuesta frente a la violencia basada en género, el acoso y la '
                             'discriminación',
                'weight': 4,
                'question': '¿La empresa u organización turística dispone de canales de reporte accesibles y '
                            'confidenciales y rutas internas y externas de actuación y derivación para casos de '
                            'violencia de género, acoso laboral y discriminación?',
                'help': '',
                'positive': 'Dispone de canales accesibles y confidenciales para reportar casos y de rutas '
                            'internas y externas de atención y derivación.',
                'action': 'Habilitar canales accesibles y confidenciales para comunicar casos de violencia, acoso '
                          'laboral y discriminación, y definir cómo brindar atención y derivar a servicios '
                          'externos.',
                'wep': 3,
                'secondary': '',
                'objective': 'O05, canales y derivación',
                'limit': 'Esta respuesta no certifica el cumplimiento de la normativa ni mide el impacto.',
                'gate': '',
                'gates_any': [],
                'activity_gate': '',
                'critical': True,
                'source_item': 'P25'},
               {'num': 29,
                'name': 'tv_carta_compromiso_alojamiento',
                'dim': 5,
                'dimension': 'Prevención y respuesta frente a la violencia basada en género, el acoso y la '
                             'discriminación',
                'weight': 0,
                'question': '¿Su establecimiento cuenta con la suscripción de la carta de compromiso que '
                            'contienen las obligaciones al Código de Conducta para la prevención de la '
                            'explotación sexual de niñas, niños y adolescentes, en establecimientos de '
                            'alojamiento turístico?',
                'help': 'Información sectorial para establecimientos de alojamiento turístico. No suma puntos '
                        'adicionales a la valoración.',
                'positive': 'Ha suscrito la carta de compromiso del Código de Conducta para prevenir la '
                            'explotación sexual de niñas, niños y adolescentes en alojamientos turísticos.',
                'action': 'Obtener y suscribir la carta de compromiso del Código de Conducta para prevenir la '
                          'explotación sexual de niñas, niños y adolescentes en establecimientos de alojamiento '
                          'turístico.',
                'wep': 3,
                'secondary': '',
                'objective': 'O04, prevención de explotación sexual',
                'limit': 'Información complementaria: no suma puntos.',
                'gate': '',
                'gates_any': [],
                'activity_gate': 'alojamiento',
                'critical': False,
                'source_item': 'P26a'},
               {'num': 30,
                'name': 'weps_16',
                'dim': 5,
                'dimension': 'Prevención y respuesta frente a la violencia basada en género, el acoso y la '
                             'discriminación',
                'weight': 4,
                'question': '¿La organización turística cuenta con el protocolo de actuación en casos de trata de '
                            'personas con fines de explotación sexual, con especial atención en niños/niñas y '
                            'adolescentes para reportar a las autoridades competentes?',
                'help': '',
                'positive': 'Cuenta con un protocolo de actuación y reporte a las autoridades en casos de trata '
                            'con fines de explotación sexual.',
                'action': 'Establecer un protocolo para activar la protección y reportar a las autoridades casos '
                          'de trata con fines de explotación sexual, con especial atención a niñas, niños y '
                          'adolescentes.',
                'wep': 3,
                'secondary': '',
                'objective': 'O04, trata y explotación sexual',
                'limit': 'Esta respuesta no certifica el cumplimiento de la normativa ni mide el impacto.',
                'gate': '',
                'gates_any': [],
                'activity_gate': '',
                'critical': True,
                'source_item': 'P26b'},
               {'num': 31,
                'name': 'weps_17',
                'dim': 5,
                'dimension': 'Prevención y respuesta frente a la violencia basada en género, el acoso y la '
                             'discriminación',
                'weight': 3,
                'question': '¿El personal de la empresa u organización turística y las personas responsables de '
                            'recibir reportes y activar rutas, han recibido capacitación específica durante los '
                            'últimos doce meses sobre violencia basada en género, acoso laboral, acoso sexual y/o '
                            'discriminación?',
                'help': '',
                'positive': 'El personal y las personas responsables de los reportes y rutas han recibido '
                            'capacitación específica en los últimos doce meses.',
                'action': 'Organizar capacitación específica para el personal y quienes reciben reportes y '
                          'activan rutas sobre violencia de género, acoso laboral y sexual y discriminación, y '
                          'realizarla al menos una vez al año.',
                'wep': 3,
                'secondary': '4',
                'objective': 'O07, formación en prevención',
                'limit': 'Esta respuesta no certifica el cumplimiento de la normativa ni mide el impacto.',
                'gate': '',
                'gates_any': [],
                'activity_gate': '',
                'critical': False,
                'source_item': 'P27'},
               {'num': 32,
                'name': 'tv_seleccion_competencias',
                'dim': 6,
                'dimension': 'Igualdad laboral, desarrollo profesional y trabajo digno',
                'weight': 3,
                'question': '¿La empresa u organización turística selecciona y contrata personal según los '
                            'conocimientos y capacidades que requiere el trabajo?',
                'help': '',
                'positive': 'Selecciona y contrata personal según los conocimientos y capacidades requeridos para '
                            'el trabajo.',
                'action': 'Definir y aplicar criterios de selección y contratación basados en los conocimientos y '
                          'capacidades que requiere cada puesto de trabajo.',
                'wep': 2,
                'secondary': '1',
                'objective': 'O01, selección y contratación',
                'limit': 'Esta respuesta no certifica el cumplimiento de la normativa ni mide el impacto.',
                'gate': 'emplea_personal',
                'gates_any': [],
                'activity_gate': '',
                'critical': False,
                'source_item': 'P28'},
               {'num': 33,
                'name': 'weps_02',
                'dim': 6,
                'dimension': 'Igualdad laboral, desarrollo profesional y trabajo digno',
                'weight': 2,
                'question': '¿La empresa u organización turística aplica criterios de igualdad de género para los '
                            'ascensos y el desarrollo profesional?',
                'help': '',
                'positive': 'Aplica criterios de igualdad de género en los ascensos y el desarrollo profesional.',
                'action': 'Establecer y aplicar criterios de igualdad de género para los ascensos y las '
                          'oportunidades de desarrollo profesional.',
                'wep': 2,
                'secondary': '1, 4',
                'objective': 'O01/O06, promoción y desarrollo',
                'limit': 'Esta respuesta no certifica el cumplimiento de la normativa ni mide el impacto.',
                'gate': 'emplea_personal',
                'gates_any': [],
                'activity_gate': '',
                'critical': False,
                'source_item': 'P29a'},
               {'num': 34,
                'name': 'tv_revision_ascensos_sexo',
                'dim': 6,
                'dimension': 'Igualdad laboral, desarrollo profesional y trabajo digno',
                'weight': 1,
                'question': '¿La empresa u organización revisa los ascensos, los cambios de cargo y el acceso a '
                            'la capacitación con datos desagregados por sexo?',
                'help': '',
                'positive': 'Revisa los ascensos, cambios de cargo y acceso a capacitación con datos '
                            'diferenciados de mujeres y hombres.',
                'action': 'Registrar y analizar los ascensos, cambios de cargo y acceso a capacitación, '
                          'diferenciando la información de mujeres y hombres.',
                'wep': 2,
                'secondary': '1, 4',
                'objective': 'O01/O06, promoción y desarrollo',
                'limit': 'Esta respuesta no certifica el cumplimiento de la normativa ni mide el impacto.',
                'gate': 'emplea_personal',
                'gates_any': [],
                'activity_gate': '',
                'critical': False,
                'source_item': 'P29b'},
               {'num': 35,
                'name': 'weps_03',
                'dim': 6,
                'dimension': 'Igualdad laboral, desarrollo profesional y trabajo digno',
                'weight': 3,
                'question': '¿La empresa u organización promueve la igualdad de género en el acceso a procesos de '
                            'capacitación y formación para fortalecer el perfil profesional?',
                'help': 'Responder sobre oportunidades y reglas de acceso a formación, aunque la plantilla actual '
                        'sea de un solo sexo.',
                'positive': 'Promueve la igualdad de acceso a capacitación y formación profesional.',
                'action': 'Organizar las oportunidades de capacitación y formación de manera que mujeres y '
                          'hombres puedan acceder a ellas en igualdad de condiciones.',
                'wep': 4,
                'secondary': '2',
                'objective': 'O06, desarrollo profesional',
                'limit': 'Esta respuesta no certifica el cumplimiento de la normativa ni mide el impacto.',
                'gate': 'emplea_personal',
                'gates_any': [],
                'activity_gate': '',
                'critical': False,
                'source_item': 'P30'},
               {'num': 36,
                'name': 'weps_04',
                'dim': 6,
                'dimension': 'Igualdad laboral, desarrollo profesional y trabajo digno',
                'weight': 4,
                'question': '¿La empresa u organización analiza anualmente las remuneraciones para identificar y '
                            'corregir diferencias salariales entre mujeres y hombres en trabajos iguales o de '
                            'igual valor?',
                'help': '',
                'positive': 'Analiza las remuneraciones cada año para identificar y corregir diferencias '
                            'salariales entre mujeres y hombres en trabajos iguales o de igual valor.',
                'action': 'Comparar cada año las remuneraciones de mujeres y hombres que realizan trabajos '
                          'iguales o de igual valor y corregir las diferencias injustificadas que se encuentren.',
                'wep': 2,
                'secondary': '1',
                'objective': 'O01, remuneración',
                'limit': 'Esta respuesta no certifica el cumplimiento de la normativa ni mide el impacto.',
                'gate': 'emplea_personal',
                'gates_any': [],
                'activity_gate': '',
                'critical': False,
                'source_item': 'P31'},
               {'num': 37,
                'name': 'tv_riesgos_laborales_genero',
                'dim': 6,
                'dimension': 'Igualdad laboral, desarrollo profesional y trabajo digno',
                'weight': 2,
                'question': '¿La empresa u organización turística identifica si las tareas, los espacios, la '
                            'carga de trabajo o los equipos de protección presentan riesgos diferentes para '
                            'mujeres y hombres?',
                'help': '',
                'positive': 'Identifica riesgos laborales que pueden afectar de forma diferente a mujeres y '
                            'hombres.',
                'action': 'Identificar los riesgos laborales asociados a las tareas, espacios, carga de trabajo y '
                          'equipos de protección, considerando cómo afectan a mujeres y hombres.',
                'wep': 3,
                'secondary': '2',
                'objective': 'Trabajo digno, seguridad y salud laboral (aporte preventivo a O01 y O05)',
                'limit': 'Esta respuesta no certifica el cumplimiento de la normativa ni mide el impacto.',
                'gate': 'emplea_personal',
                'gates_any': [],
                'activity_gate': '',
                'critical': False,
                'source_item': 'P32a'},
               {'num': 38,
                'name': 'tv_prevencion_riesgos_laborales',
                'dim': 6,
                'dimension': 'Igualdad laboral, desarrollo profesional y trabajo digno',
                'weight': 2,
                'question': '¿La empresa u organización turística aplica medidas para prevenir los riesgos '
                            'identificados, considerando las necesidades de mujeres y hombres?',
                'help': 'Considere las medidas aplicadas en relación con los riesgos identificados y las '
                        'necesidades de mujeres y hombres.',
                'positive': 'Aplica medidas para prevenir los riesgos identificados considerando las necesidades '
                            'de mujeres y hombres.',
                'action': 'Poner en marcha medidas que prevengan los riesgos laborales identificados y respondan '
                          'a las necesidades de mujeres y hombres.',
                'wep': 3,
                'secondary': '2',
                'objective': 'Trabajo digno, seguridad y salud laboral',
                'limit': 'Esta respuesta no certifica el cumplimiento de la normativa ni mide el impacto.',
                'gate': 'emplea_personal',
                'gates_any': [],
                'activity_gate': '',
                'critical': False,
                'source_item': 'P32b'},
               {'num': 39,
                'name': 'weps_18',
                'dim': 6,
                'dimension': 'Igualdad laboral, desarrollo profesional y trabajo digno',
                'weight': 3,
                'question': '¿La empresa u organización turística realiza capacitaciones para que su personal '
                            'promueva la igualdad entre mujeres y hombres en el trabajo y en los servicios '
                            'turísticos?',
                'help': '',
                'positive': 'Capacita al personal para promover la igualdad entre mujeres y hombres en el trabajo '
                            'y los servicios turísticos.',
                'action': 'Organizar y realizar capacitaciones para que el personal promueva la igualdad entre '
                          'mujeres y hombres en el trabajo y en los servicios turísticos.',
                'wep': 4,
                'secondary': '',
                'objective': 'O07, formación en igualdad',
                'limit': 'Esta respuesta no certifica el cumplimiento de la normativa ni mide el impacto.',
                'gate': 'emplea_personal',
                'gates_any': [],
                'activity_gate': '',
                'critical': False,
                'source_item': 'P33'}],
 'access_label': 'Para ingresar posteriormente al visualizador o dashboard, cree un código de acceso que contenga '
                 'al menos un número, una letra mayúscula y un signo. Conserve este código al finalizar el '
                 'formulario.',
 'field_labels': {'consentimiento': '¿La persona que responde acepta registrar la información de la empresa u '
                                    'organización para este diagnóstico?',
                  'nombre_legal': 'Nombre legal de la empresa u organización',
                  'ruc': 'Número de RUC',
                  'registro_turistico': 'Número de registro turístico (si no dispone de él, escriba «No '
                                        'dispone»).',
                  'CLAVE': 'Para ingresar posteriormente al visualizador o dashboard, cree un código de acceso '
                           'que contenga al menos un número, una letra mayúscula y un signo. Conserve este código '
                           'al finalizar el formulario.',
                  'actividad_turistica': 'Actividad turística principal',
                  'provincia_operacion': 'Provincia de operación',
                  'canton_operacion': 'Cantón de operación',
                  'contacto_nombre': 'Persona de contacto o punto focal',
                  'contacto_correo': 'Correo de contacto',
                  'contacto_telefono': 'Teléfono de contacto',
                  'emplea_personal': '¿La empresa u organización turística tiene personal que trabaja de forma '
                                     'habitual en su operación?',
                  'tiene_proveedores': '¿La empresa u organización turística compra bienes o servicios a '
                                       'proveedores?',
                  'vinculo_comunidad': '¿La empresa u organización turística desarrolla actividades o contrata '
                                       'servicios con una comunidad local?',
                  'atiende_turistas': '¿La empresa u organización turística presta servicios directamente a '
                                      'turistas?',
                  'weps_31': '¿La empresa u organización turística cuenta con un plan de igualdad de género '
                             'vigente?',
                  'tv_plan_etapas': '¿El plan de igualdad de género ha sido redactado, aprobado, implementado, '
                                    'comunicado?',
                  'weps_06': '¿La empresa u organización turística ha designado una instancia responsable (Comité '
                             'de Género u otra) o punto focal, con funciones definidas para implementar acciones '
                             'de igualdad de género?',
                  'weps_05': '¿Las empresas u organizaciones aplican medidas concretas para aumentar la '
                             'participación de las mujeres en cargos de liderazgo, administración o de toma de '
                             'decisiones o áreas donde participan mayoritariamente los hombres en el sector '
                             'turístico?',
                  'weps_28': '¿La empresa monitorea y sistematiza las acciones del Plan de Igualdad, revisa al '
                             'menos anualmente sus avances y adopta decisiones o ajustes con base en los '
                             'resultados?',
                  'weps_30': '¿La empresa u organización comunica sus acciones y avances en igualdad de género '
                             'mediante documentos de respaldo?',
                  'tv_comunicacion_igualdad_detalle': 'Detalle los documentos de respaldo utilizados para '
                                                      'comunicar acciones y avances en igualdad de género.',
                  'weps_33': '¿La empresa u organización identifica anualmente las necesidades de cuidado y '
                             'conciliación de su personal, considerando niñas y niños, adultos mayores, personas '
                             'con discapacidad y personas con movilidad reducida?',
                  'weps_07': '¿La empresa u organización turística cumple con los derechos de maternidad, '
                             'paternidad, lactancia y los permisos de cuidado, incluidos los servicios de cuidado '
                             'infantil y los espacios de lactancia que le correspondan según su régimen laboral y '
                             'sus obligaciones?',
                  'weps_08': '¿La empresa u organización aplica medidas de organización del trabajo que facilitan '
                             'la conciliación y los cuidados, como flexibilidad horaria, permisos, adaptación de '
                             'turnos, teletrabajo o retorno progresivo?',
                  'weps_35': '¿La empresa u organización registra la aplicación de las acciones, medidas, y/o '
                             'estrategias de cuidado que han sido requeridas por hombres y mujeres?',
                  'tv_cuidados_comunicacion': '¿La empresa u organización comunica las acciones, medidas o '
                                              'estrategias de cuidado aplicadas?',
                  'tv_cuidados_visitantes': '¿La empresa u organización turística ofrece apoyos para facilitar la '
                                            'participación de quienes visitan sus instalaciones o realizan sus '
                                            'actividades en compañía de niñas, niños u otras personas que '
                                            'requieren cuidados?',
                  'tv_cuidados_visitantes_detalle': 'Indique qué apoyos ofrece.',
                  'tv_cuidados_visitantes_informacion': '¿La empresa u organización turística informa a las '
                                                        'personas visitantes, antes de reservar o participar, '
                                                        'sobre los apoyos de cuidado disponibles y las '
                                                        'condiciones de la actividad que deben tener en cuenta '
                                                        'para organizar los cuidados?',
                  'weps_39': '¿La empresa u organización implementa medidas para priorizar o facilitar la '
                             'participación de empresas y/o emprendimientos liderados por mujeres, organizaciones '
                             'comunitarias y proveedores locales en su cadena de valor?',
                  'weps_24': '¿La empresa u organización turística incorpora criterios y compromisos de igualdad '
                             'de género y prevención de violencia y/o acoso en la selección y vinculación con '
                             'proveedores?',
                  'tv_proveedores_respuesta_vbg': '¿La empresa u organización cuenta con procedimiento de '
                                                  'actuación ante situaciones de violencia de género, acoso, '
                                                  'abuso o discriminación?',
                  'weps_21': '¿La empresa u organización implementa acciones para fortalecer las capacidades de '
                             'sus proveedores locales (grupos de mujeres) en su cadena de valor?',
                  'weps_26': '¿La empresa u organización turística establece y cumple condiciones claras de '
                             'remuneración y pago con sus proveedores y comunidades, reconociendo el aporte de '
                             'las mujeres en los servicios prestados?',
                  'weps_27': 'La empresa u organización turística acuerda la difusión de los saberes ancestrales '
                             'de mujeres vinculados con la conservación y el patrimonio cultural, uso de '
                             'conocimientos, imágenes y/o expresiones culturales.',
                  'weps_36': '¿La empresa u organización turística aplica medidas para que mujeres y hombres que '
                             'utilizan y/o visitan sus servicios tengan las mismas oportunidades de participar en '
                             'las actividades de la experiencia turística?',
                  'weps_37': '¿La empresa u organización turística informa a sus visitantes sobre códigos de '
                             'conducta que promueven la igualdad y la no discriminación durante la experiencia '
                             'turística?',
                  'weps_38': '¿La empresa u organización turística recoge la opinión de sus visitantes, de manera '
                             'desagregada entre hombres y mujeres, para conocer su percepción sobre el acceso y '
                             'disfrute de los servicios?',
                  'tv_opiniones_mejoras': '¿La empresa u organización turística utiliza las opiniones de sus '
                                          'visitantes para incorporar mejoras que promuevan la igualdad de género '
                                          'y la no discriminación en la experiencia turística?',
                  'weps_23': '¿La experiencia turística reconoce, rescata y da a conocer los aportes y saberes de '
                             'las mujeres en la historia y en la cultura local durante las actividades?',
                  'weps_22': '¿La empresa u organización turística cuenta con lineamientos para asegurar el uso '
                             'de lenguaje, imágenes y mensajes libres de estereotipos y de discriminación contra '
                             'las mujeres para presentar y desarrollar sus experiencias turísticas?',
                  'weps_09': '¿La empresa u organización cuenta con una política o declaración vigente de cero '
                             'tolerancia frente a la violencia basada en género, el acoso laboral?',
                  'tv_politica_aprobada_difundida': '¿La política ha sido aprobada y difundida?',
                  'weps_12': '¿La empresa u organización dispone de un protocolo o procedimiento escrito para '
                             'prevenir y actuar frente a violencia basada en género, acoso laboral, acoso sexual '
                             'y discriminación en el sector turismo?',
                  'weps_15': '¿La empresa u organización turística dispone de canales de reporte accesibles y '
                             'confidenciales y rutas internas y externas de actuación y derivación para casos de '
                             'violencia de género, acoso laboral y discriminación?',
                  'tv_carta_compromiso_alojamiento': '¿Su establecimiento cuenta con la suscripción de la carta '
                                                     'de compromiso que contienen las obligaciones al Código de '
                                                     'Conducta para la prevención de la explotación sexual de '
                                                     'niñas, niños y adolescentes, en establecimientos de '
                                                     'alojamiento turístico?',
                  'weps_16': '¿La organización turística cuenta con el protocolo de actuación en casos de trata '
                             'de personas con fines de explotación sexual, con especial atención en niños/niñas y '
                             'adolescentes para reportar a las autoridades competentes?',
                  'weps_17': '¿El personal de la empresa u organización turística y las personas responsables de '
                             'recibir reportes y activar rutas, han recibido capacitación específica durante los '
                             'últimos doce meses sobre violencia basada en género, acoso laboral, acoso sexual '
                             'y/o discriminación?',
                  'tv_seleccion_competencias': '¿La empresa u organización turística selecciona y contrata '
                                               'personal según los conocimientos y capacidades que requiere el '
                                               'trabajo?',
                  'weps_02': '¿La empresa u organización turística aplica criterios de igualdad de género para '
                             'los ascensos y el desarrollo profesional?',
                  'tv_revision_ascensos_sexo': '¿La empresa u organización revisa los ascensos, los cambios de '
                                               'cargo y el acceso a la capacitación con datos desagregados por '
                                               'sexo?',
                  'weps_03': '¿La empresa u organización promueve la igualdad de género en el acceso a procesos '
                             'de capacitación y formación para fortalecer el perfil profesional?',
                  'weps_04': '¿La empresa u organización analiza anualmente las remuneraciones para identificar y '
                             'corregir diferencias salariales entre mujeres y hombres en trabajos iguales o de '
                             'igual valor?',
                  'tv_riesgos_laborales_genero': '¿La empresa u organización turística identifica si las tareas, '
                                                 'los espacios, la carga de trabajo o los equipos de protección '
                                                 'presentan riesgos diferentes para mujeres y hombres?',
                  'tv_prevencion_riesgos_laborales': '¿La empresa u organización turística aplica medidas para '
                                                     'prevenir los riesgos identificados, considerando las '
                                                     'necesidades de mujeres y hombres?',
                  'weps_18': '¿La empresa u organización turística realiza capacitaciones para que su personal '
                             'promueva la igualdad entre mujeres y hombres en el trabajo y en los servicios '
                             'turísticos?',
                  'compromisos_iniciales': '¿En qué uno o dos temas concentrará la empresa u organización sus '
                                           'primeras acciones?',
                  'plazo_inicial': '¿En qué plazo revisará la empresa u organización sus primeras acciones?',
                  'tv_evidencia_documental': 'Adjunte, si lo desea, un documento que respalde las medidas que ya '
                                             'realiza la empresa u organización.'},
 'province_codes': {'prov_01': 'Azuay',
                    'prov_02': 'Bolívar',
                    'prov_03': 'Cañar',
                    'prov_04': 'Carchi',
                    'prov_05': 'Cotopaxi',
                    'prov_06': 'Chimborazo',
                    'prov_07': 'El Oro',
                    'prov_08': 'Esmeraldas',
                    'prov_09': 'Guayas',
                    'prov_10': 'Imbabura',
                    'prov_11': 'Loja',
                    'prov_12': 'Los Ríos',
                    'prov_13': 'Manabí',
                    'prov_14': 'Morona Santiago',
                    'prov_15': 'Napo',
                    'prov_16': 'Pastaza',
                    'prov_17': 'Pichincha',
                    'prov_18': 'Tungurahua',
                    'prov_19': 'Zamora Chinchipe',
                    'prov_20': 'Galápagos',
                    'prov_21': 'Sucumbíos',
                    'prov_22': 'Orellana',
                    'prov_23': 'Santo Domingo de los Tsáchilas',
                    'prov_24': 'Santa Elena'},
 'provinces': {'Azuay': (-2.9001, -79.0059),
               'Bolívar': (-1.5926, -79.0009),
               'Cañar': (-2.5589, -78.9388),
               'Carchi': (0.8119, -77.7173),
               'Chimborazo': (-1.6731, -78.6483),
               'Cotopaxi': (-0.9333, -78.6167),
               'El Oro': (-3.2581, -79.9554),
               'Esmeraldas': (0.9682, -79.6517),
               'Galápagos': (-0.9538, -90.9656),
               'Guayas': (-2.1709, -79.9224),
               'Imbabura': (0.3517, -78.1223),
               'Loja': (-3.9931, -79.2042),
               'Los Ríos': (-1.8022, -79.5344),
               'Manabí': (-1.0546, -80.4545),
               'Morona Santiago': (-2.3087, -78.1114),
               'Napo': (-0.9938, -77.8129),
               'Orellana': (-0.4664, -76.9868),
               'Pastaza': (-1.4924, -78.0026),
               'Pichincha': (-0.1807, -78.4678),
               'Santa Elena': (-2.2267, -80.8587),
               'Santo Domingo de los Tsáchilas': (-0.2531, -79.1754),
               'Sucumbíos': (0.086, -76.889),
               'Tungurahua': (-1.2491, -78.6168),
               'Zamora Chinchipe': (-4.0692, -78.9567)},
 'resources': [('Kit de herramientas',
                'https://drive.google.com/file/d/1HptIHOysGnvgHqDwnZtF378xBlzN-7Qf/view?usp=sharing',
                'https://drive.google.com/uc?export=download&id=1HptIHOysGnvgHqDwnZtF378xBlzN-7Qf'),
               ('Protocolo Turismo Violeta',
                'https://drive.google.com/file/d/1RCn4RY32XfRb17PY6KUqQTweVFdV7OkJ/view?usp=sharing',
                'https://drive.google.com/uc?export=download&id=1RCn4RY32XfRb17PY6KUqQTweVFdV7OkJ'),
               ('Prevención de explotación sexual de niñas, niños y adolescentes',
                'https://drive.google.com/file/d/11fCKoWBOz4bySCaGcq8w9-8jVMkViLvy/view?usp=sharing',
                'https://drive.google.com/uc?export=download&id=11fCKoWBOz4bySCaGcq8w9-8jVMkViLvy'),
               ('Seguridad en el turismo',
                'https://drive.google.com/file/d/1qfi0A43nPG_ES4C5DWIt3s3Gbewnl0Id/view?usp=sharing',
                'https://drive.google.com/uc?export=download&id=1qfi0A43nPG_ES4C5DWIt3s3Gbewnl0Id')],
 'plan_options': {'redactado': 'Redactado',
                  'aprobado': 'Aprobado',
                  'implementado': 'Implementado',
                  'comunicado': 'Comunicado'},
 'commitment_options': {'d01': 'Gobernanza, compromiso institucional y liderazgo',
                        'd02': 'Corresponsabilidad de los cuidados y bienestar',
                        'd03': 'Cadena de valor, proveedores, comunidades y territorio',
                        'd04': 'Experiencias turísticas con enfoque de igualdad de género',
                        'd05': 'Prevención y respuesta frente a la violencia basada en género, el acoso y la '
                               'discriminación',
                        'd06': 'Igualdad laboral, desarrollo profesional y trabajo digno'},
 'export': {'name': 'TURISMO',
            'data_url_xlsx': 'https://eu.kobotoolbox.org/api/v2/assets/aNkhE5Duz8KUKnmWprvmGj/export-settings/esBoyPbm9atXfvUAYUgBFZx/data.xlsx',
            'data_url_csv': 'https://eu.kobotoolbox.org/api/v2/assets/aNkhE5Duz8KUKnmWprvmGj/export-settings/esBoyPbm9atXfvUAYUgBFZx/data.csv'},
 'legacy_export_urls': ['https://eu.kobotoolbox.org/api/v2/assets/aNkhE5Duz8KUKnmWprvmGj/export-settings/esiszWGaPvmxknKyqMd7UdQ/data.xlsx',
                        'https://eu.kobotoolbox.org/api/v2/assets/aNkhE5Duz8KUKnmWprvmGj/export-settings/esiszWGaPvmxknKyqMd7UdQ/data.csv'],
 'activity_options': {'alojamiento': 'Alojamiento',
                      'operadora_turistica': 'Operadora turística',
                      'agencia_viajes': 'Agencia de viajes',
                      'dmc': 'Empresa de gestión de destinos (DMC)',
                      'turismo_comunitario': 'Turismo comunitario',
                      'guianza': 'Guianza turística',
                      'transporte_turistico': 'Transporte turístico',
                      'bienestar': 'Bienestar, spa o termalismo',
                      'alimentos_bebidas': 'Alimentos y bebidas',
                      'proveedor_servicios': 'Proveedor de servicios turísticos',
                      'otro': 'Otro'},
 'field_aliases': {'CLAVE': ['Para ingresar posteriormente al dashboard, cree un código de acceso que contenga al '
                             'menos un número, una letra mayúscula y un signo. Conserve este código al finalizar '
                             'el formulario.'],
                   'registro_turistico': ['Número de registro turístico, si dispone de él'],
                   'compromisos_iniciales': ['¿En qué una o dos categorías concentrará la empresa u organización '
                                             'sus primeras acciones?'],
                   'tv_evidencia_documental': ['Adjunte, si lo desea, un documento que respalde las prácticas '
                                               'declaradas.']}}
DIMENSIONS = SCREENING_SPEC['dimensions']
QUESTIONS = SCREENING_SPEC['questions']
QUESTION_MAP = {q['name']: q for q in QUESTIONS}
PROFILE_FIELDS = ('emplea_personal', 'tiene_proveedores', 'vinculo_comunidad', 'atiende_turistas')
PLAN_STAGES = (('redactado',
  'El plan de igualdad está redactado.',
  'Confirmar si el plan está redactado y, si todavía no lo está, dejar por escrito los objetivos, acciones y '
  'responsables.'),
 ('aprobado',
  'El plan de igualdad está aprobado.',
  'Confirmar si el plan tiene aprobación y, si falta, gestionarla con la instancia responsable.'),
 ('implementado',
  'El plan de igualdad está en ejecución.',
  'Confirmar qué acciones del plan están en marcha y poner en marcha las que falten.'),
 ('comunicado',
  'El plan de igualdad se ha dado a conocer.',
  'Confirmar si el plan se ha dado a conocer y comunicarlo a quienes deban aplicarlo si todavía no lo conocen.'))
PLAN_NO_ACTION = 'Elaborar un plan de igualdad de género con objetivos, acciones, responsables y plazos.'
PLAN_STATE = {'no': 'La empresa u organización no cuenta con un plan de igualdad de género vigente.', 'si': 'La empresa u organización cuenta con un plan de igualdad de género vigente.', 'unknown': 'Falta confirmar si la empresa u organización cuenta con un plan de igualdad de género vigente.'}
REVISED_MESSAGES = {'weps_31': {'avances': 'Cuenta con un plan de igualdad de género vigente.',
             'acciones': 'Elaborar y poner en marcha un plan de igualdad de género con objetivos, acciones, '
                         'responsables y plazos.',
             'verificar': 'Confirmar si cuenta con un plan de igualdad vigente.'},
 'weps_06': {'avances': 'Cuenta con una persona o equipo responsable de las acciones de igualdad, con funciones '
                        'definidas.',
             'acciones': 'Designar una persona o equipo responsable de las acciones de igualdad y definir sus '
                         'funciones.',
             'verificar': 'Confirmar si hay una persona o equipo responsable con funciones definidas.'},
 'weps_05': {'avances': 'Aplica medidas para aumentar la participación de las mujeres en puestos de liderazgo, '
                        'administración, decisión y áreas con predominio masculino.',
             'acciones': 'Identificar las barreras que limitan la participación de las mujeres y poner en marcha '
                         'medidas para ampliar sus oportunidades en puestos de liderazgo, administración, decisión y '
                         'áreas con predominio masculino.',
             'verificar': 'Confirmar si se aplican medidas para ampliar la participación de las mujeres.'},
 'weps_28': {'avances': 'Da seguimiento a las acciones del plan de igualdad, revisa sus avances al menos una vez al '
                        'año y realiza ajustes cuando es necesario.',
             'acciones': 'Establecer un seguimiento de las acciones del plan, registrar los resultados y revisar sus '
                         'avances al menos una vez al año para decidir mejoras.',
             'verificar': 'Confirmar si se realiza el seguimiento anual del plan y se toman decisiones a partir de sus '
                          'resultados.'},
 'weps_30': {'avances': 'Comunica sus acciones y avances en igualdad de género con documentos de respaldo.',
             'acciones': 'Registrar las acciones y avances en igualdad de género, reunir los documentos que los '
                         'respalden y darlos a conocer.',
             'verificar': 'Confirmar si comunica sus acciones y avances con documentos de respaldo.'},
 'weps_33': {'avances': 'Identifica cada año las necesidades de cuidado y conciliación de su personal.',
             'acciones': 'Consultar al personal cada año sobre sus necesidades de cuidado y conciliación, incluidas '
                         'las de quienes cuidan a niñas, niños, personas mayores o personas con discapacidad o '
                         'movilidad reducida.',
             'verificar': 'Confirmar si identifica anualmente las necesidades de cuidado del personal.'},
 'weps_07': {'avances': 'Cumple los derechos, permisos y servicios de maternidad, paternidad, lactancia y cuidado que '
                        'le corresponden.',
             'acciones': 'Identificar los derechos, permisos, servicios de cuidado infantil y espacios de lactancia '
                         'que corresponden a la empresa y garantizar aquellos que aún no cumple.',
             'verificar': 'Confirmar si cumple los derechos, permisos y servicios de cuidado que le corresponden.'},
 'weps_08': {'avances': 'Aplica medidas de organización del trabajo que facilitan la conciliación y los cuidados.',
             'acciones': 'Poner en marcha medidas que faciliten la conciliación y el cuidado, como horarios flexibles, '
                         'permisos o adaptación de turnos, según las necesidades del personal.',
             'verificar': 'Confirmar si aplica medidas de conciliación y cuidado.'},
 'weps_35': {'avances': 'Registra las medidas de cuidado solicitadas y aplicadas a mujeres y hombres.',
             'acciones': 'Establecer un registro de las medidas de cuidado solicitadas y utilizadas por el personal, '
                         'distinguiendo las de mujeres y hombres.',
             'verificar': 'Confirmar si registra las medidas de cuidado solicitadas y aplicadas.'},
 'tv_cuidados_comunicacion': {'avances': 'Da a conocer al personal las medidas de cuidado que aplica.',
                              'acciones': 'Informar al personal sobre las medidas de cuidado que se ofrecen y cómo '
                                          'acceder a ellas.',
                              'verificar': 'Confirmar si informa al personal sobre las medidas de cuidado.'},
 'tv_cuidados_visitantes': {'avances': 'Ofrece apoyos de cuidado a las personas visitantes que los necesitan.',
                            'acciones': 'Identificar las necesidades de cuidado de las personas visitantes y ofrecer '
                                        'apoyos, como pausas, ajustes de horarios o espacios de descanso, según la '
                                        'actividad turística.',
                            'verificar': 'Confirmar si ofrece apoyos de cuidado a visitantes.'},
 'tv_cuidados_visitantes_informacion': {'avances': 'Informa a visitantes antes de reservar o participar sobre los '
                                                   'apoyos y las condiciones para organizar sus cuidados.',
                                        'acciones': 'Informar a visitantes, antes de reservar o participar, sobre los '
                                                    'apoyos de cuidado disponibles y las condiciones de la actividad.',
                                        'verificar': 'Confirmar si informa previamente sobre los apoyos y las '
                                                     'condiciones de cuidado.'},
 'weps_39': {'avances': 'Aplica medidas que facilitan la participación de negocios liderados por mujeres, '
                        'organizaciones comunitarias y proveedores locales.',
             'acciones': 'Establecer y aplicar medidas que faciliten la participación de emprendimientos liderados por '
                         'mujeres, organizaciones comunitarias y proveedores locales en las compras y servicios.',
             'verificar': 'Confirmar si facilita la participación de negocios de mujeres, organizaciones comunitarias '
                          'y proveedores locales.'},
 'weps_24': {'avances': 'Incluye criterios de igualdad y prevención de violencia y acoso al seleccionar y trabajar con '
                        'proveedores.',
             'acciones': 'Incorporar criterios y compromisos de igualdad de género y prevención de violencia y acoso '
                         'al seleccionar y trabajar con proveedores.',
             'verificar': 'Confirmar si incorpora criterios de igualdad y prevención de violencia en la relación con '
                          'proveedores.'},
 'tv_proveedores_respuesta_vbg': {'avances': 'Cuenta con un procedimiento para actuar ante violencia de género, acoso, '
                                             'abuso o discriminación.',
                                  'acciones': 'Al elaborar el protocolo de la dimensión 5, incluir los pasos para '
                                              'actuar ante violencia de género, acoso, abuso o discriminación también '
                                              'en la relación con proveedores.',
                                  'verificar': 'Confirmar si cuenta con un procedimiento para actuar ante violencia, '
                                               'acoso, abuso o discriminación.'},
 'weps_21': {'avances': 'Realiza acciones para fortalecer las capacidades de grupos de mujeres proveedoras locales.',
             'acciones': 'Consultar a los grupos de mujeres proveedoras locales sobre sus necesidades y organizar '
                         'actividades de formación o apoyo que fortalezcan sus capacidades.',
             'verificar': 'Confirmar si realiza acciones de apoyo a grupos de mujeres proveedoras locales.'},
 'weps_26': {'avances': 'Establece y cumple condiciones claras de pago con proveedores y comunidades, reconociendo el '
                        'aporte de las mujeres.',
             'acciones': 'Acordar condiciones claras de remuneración y pago con proveedores y comunidades, reconocer '
                         'el trabajo de las mujeres y garantizar el cumplimiento de los acuerdos.',
             'verificar': 'Confirmar si establece y cumple condiciones claras de remuneración y pago.'},
 'weps_27': {'avances': 'Acuerda con las mujeres involucradas la difusión de sus saberes y el uso de conocimientos, '
                        'imágenes y expresiones culturales.',
             'acciones': 'Acordar con las mujeres involucradas cómo se difundirán sus saberes y cómo se utilizarán sus '
                         'conocimientos, imágenes y expresiones culturales.',
             'verificar': 'Confirmar si existen acuerdos sobre la difusión de saberes y el uso de conocimientos e '
                          'imágenes.'},
 'weps_36': {'avances': 'Aplica medidas para que mujeres y hombres tengan las mismas oportunidades de participar en '
                        'las actividades turísticas.',
             'acciones': 'Identificar qué dificulta la participación de mujeres u hombres en las actividades '
                         'turísticas y aplicar medidas que garanticen las mismas oportunidades.',
             'verificar': 'Confirmar si aplica medidas de igualdad de participación en las actividades turísticas.'},
 'weps_37': {'avances': 'Informa a visitantes sobre códigos de conducta que promueven la igualdad y la no '
                        'discriminación.',
             'acciones': 'Definir pautas de conducta que promuevan la igualdad y la no discriminación, si aún no '
                         'existen, y darlas a conocer a las personas visitantes.',
             'verificar': 'Confirmar si informa a visitantes sobre los códigos de conducta.'},
 'weps_38': {'avances': 'Recoge las opiniones de visitantes, diferenciando las respuestas de mujeres y hombres.',
             'acciones': 'Recoger las opiniones de visitantes sobre el acceso y disfrute de los servicios, '
                         'distinguiendo las respuestas de mujeres y hombres.',
             'verificar': 'Confirmar si recoge opiniones de visitantes diferenciando las respuestas de mujeres y '
                          'hombres.'},
 'tv_opiniones_mejoras': {'avances': 'Utiliza las opiniones de visitantes para introducir mejoras de igualdad y no '
                                     'discriminación.',
                          'acciones': 'Utilizar las opiniones de visitantes para definir y poner en marcha mejoras que '
                                      'favorezcan la igualdad de género y la no discriminación.',
                          'verificar': 'Confirmar si utiliza las opiniones de visitantes para introducir mejoras de '
                                       'igualdad.'},
 'weps_23': {'avances': 'Reconoce y da a conocer los aportes y saberes de las mujeres en la historia y cultura local '
                        'durante las actividades turísticas.',
             'acciones': 'Incorporar a las actividades turísticas los aportes y saberes de las mujeres en la historia '
                         'y la cultura local, y darlos a conocer a visitantes.',
             'verificar': 'Confirmar si reconoce y da a conocer los aportes y saberes de las mujeres.'},
 'weps_22': {'avances': 'Cuenta con pautas para usar lenguaje, imágenes y mensajes libres de estereotipos y '
                        'discriminación contra las mujeres.',
             'acciones': 'Establecer pautas para utilizar lenguaje, imágenes y mensajes libres de estereotipos y '
                         'discriminación contra las mujeres en la presentación y desarrollo de las experiencias '
                         'turísticas.',
             'verificar': 'Confirmar si cuenta con pautas de comunicación libres de estereotipos y discriminación.'},
 'weps_09': {'avances': 'Cuenta con una política o declaración vigente de cero tolerancia frente a la violencia basada '
                        'en género y el acoso laboral.',
             'acciones': 'Elaborar o adoptar una política de cero tolerancia frente a la violencia basada en género y '
                         'el acoso laboral, y establecer el compromiso de cumplirla.',
             'verificar': 'Confirmar si cuenta con una política de cero tolerancia vigente.'},
 'tv_politica_aprobada_difundida': {'avances': 'Ha aprobado y dado a conocer la política de cero tolerancia.',
                                    'acciones': 'Gestionar la aprobación de la política de cero tolerancia y darla a '
                                                'conocer a las personas que deben aplicarla.',
                                    'verificar': 'Confirmar si la política ha sido aprobada y difundida.'},
 'weps_12': {'avances': 'Cuenta con un protocolo o procedimiento escrito para prevenir y atender la violencia, el '
                        'acoso y la discriminación.',
             'acciones': 'Elaborar y poner en marcha un protocolo escrito para prevenir y atender la violencia de '
                         'género, el acoso laboral y sexual y la discriminación, con pasos y responsables claros.',
             'verificar': 'Confirmar si cuenta con un protocolo escrito de prevención y actuación.'},
 'weps_15': {'avances': 'Dispone de canales accesibles y confidenciales para reportar casos y de rutas internas y '
                        'externas de atención y derivación.',
             'acciones': 'Habilitar canales accesibles y confidenciales para comunicar casos de violencia, acoso '
                         'laboral y discriminación, y definir cómo brindar atención y derivar a servicios externos.',
             'verificar': 'Confirmar si dispone de canales confidenciales y rutas de actuación y derivación.'},
 'tv_carta_compromiso_alojamiento': {'avances': 'Ha suscrito la carta de compromiso del Código de Conducta para '
                                                'prevenir la explotación sexual de niñas, niños y adolescentes en '
                                                'alojamientos turísticos.',
                                     'acciones': 'Obtener y suscribir la carta de compromiso del Código de Conducta '
                                                 'para prevenir la explotación sexual de niñas, niños y adolescentes '
                                                 'en establecimientos de alojamiento turístico.',
                                     'verificar': 'Confirmar si ha suscrito la carta de compromiso del Código de '
                                                  'Conducta.'},
 'weps_16': {'avances': 'Cuenta con un protocolo de actuación y reporte a las autoridades en casos de trata con fines '
                        'de explotación sexual.',
             'acciones': 'Establecer un protocolo para activar la protección y reportar a las autoridades casos de '
                         'trata con fines de explotación sexual, con especial atención a niñas, niños y adolescentes.',
             'verificar': 'Confirmar si cuenta con un protocolo de actuación y reporte ante trata con fines de '
                          'explotación sexual.'},
 'weps_17': {'avances': 'El personal y las personas responsables de los reportes y rutas han recibido capacitación '
                        'específica en los últimos doce meses.',
             'acciones': 'Organizar capacitación específica para el personal y quienes reciben reportes y activan '
                         'rutas sobre violencia de género, acoso laboral y sexual y discriminación, y realizarla al '
                         'menos una vez al año.',
             'verificar': 'Confirmar si el personal y las personas responsables recibieron capacitación específica en '
                          'los últimos doce meses.'},
 'tv_seleccion_competencias': {'avances': 'Selecciona y contrata personal según los conocimientos y capacidades '
                                          'requeridos para el trabajo.',
                               'acciones': 'Definir y aplicar criterios de selección y contratación basados en los '
                                           'conocimientos y capacidades que requiere cada puesto de trabajo.',
                               'verificar': 'Confirmar si selecciona y contrata según los conocimientos y capacidades '
                                            'requeridos.'},
 'weps_02': {'avances': 'Aplica criterios de igualdad de género en los ascensos y el desarrollo profesional.',
             'acciones': 'Establecer y aplicar criterios de igualdad de género para los ascensos y las oportunidades '
                         'de desarrollo profesional.',
             'verificar': 'Confirmar si aplica criterios de igualdad de género en ascensos y desarrollo profesional.'},
 'tv_revision_ascensos_sexo': {'avances': 'Revisa los ascensos, cambios de cargo y acceso a capacitación con datos '
                                          'diferenciados de mujeres y hombres.',
                               'acciones': 'Registrar y analizar los ascensos, cambios de cargo y acceso a '
                                           'capacitación, diferenciando la información de mujeres y hombres.',
                               'verificar': 'Confirmar si revisa los ascensos, cambios de cargo y capacitación con '
                                            'datos diferenciados.'},
 'weps_03': {'avances': 'Promueve la igualdad de acceso a capacitación y formación profesional.',
             'acciones': 'Organizar las oportunidades de capacitación y formación de manera que mujeres y hombres '
                         'puedan acceder a ellas en igualdad de condiciones.',
             'verificar': 'Confirmar si promueve la igualdad de acceso a la formación profesional.'},
 'weps_04': {'avances': 'Analiza las remuneraciones cada año para identificar y corregir diferencias salariales entre '
                        'mujeres y hombres en trabajos iguales o de igual valor.',
             'acciones': 'Comparar cada año las remuneraciones de mujeres y hombres que realizan trabajos iguales o de '
                         'igual valor y corregir las diferencias injustificadas que se encuentren.',
             'verificar': 'Confirmar si analiza las remuneraciones anualmente y corrige diferencias injustificadas.'},
 'tv_riesgos_laborales_genero': {'avances': 'Identifica riesgos laborales que pueden afectar de forma diferente a '
                                            'mujeres y hombres.',
                                 'acciones': 'Identificar los riesgos laborales asociados a las tareas, espacios, '
                                             'carga de trabajo y equipos de protección, considerando cómo afectan a '
                                             'mujeres y hombres.',
                                 'verificar': 'Confirmar si identifica riesgos laborales diferenciados.'},
 'tv_prevencion_riesgos_laborales': {'avances': 'Aplica medidas para prevenir los riesgos identificados considerando '
                                                'las necesidades de mujeres y hombres.',
                                     'acciones': 'Poner en marcha medidas que prevengan los riesgos laborales '
                                                 'identificados y respondan a las necesidades de mujeres y hombres.',
                                     'verificar': 'Confirmar si aplica medidas de prevención de los riesgos '
                                                  'identificados.'},
 'weps_18': {'avances': 'Capacita al personal para promover la igualdad entre mujeres y hombres en el trabajo y los '
                        'servicios turísticos.',
             'acciones': 'Organizar y realizar capacitaciones para que el personal promueva la igualdad entre mujeres '
                         'y hombres en el trabajo y en los servicios turísticos.',
             'verificar': 'Confirmar si realiza capacitaciones para promover la igualdad en el trabajo y los servicios '
                          'turísticos.'}}
CONDITIONAL_ACTIONS = {'weps_28': ('weps_31',
             'no',
             'Una vez que cuente con un plan de igualdad, establecer cómo registrar sus acciones y revisar sus avances '
             'al menos una vez al año para decidir mejoras.',
             'Establecer un seguimiento de las acciones del plan, registrar los resultados y revisar sus avances al '
             'menos una vez al año para decidir mejoras.'),
 'weps_35': ('weps_08',
             'no',
             'Registrar las medidas de cuidado que ya se soliciten o utilicen y, si aún no existen, establecer el '
             'registro desde que comiencen a ofrecerse, distinguiendo las solicitudes de mujeres y hombres.',
             'Establecer un registro de las medidas de cuidado solicitadas y utilizadas por el personal, distinguiendo '
             'las de mujeres y hombres.'),
 'tv_cuidados_comunicacion': ('weps_08',
                              'no',
                              'Dar a conocer las medidas de cuidado que ya se ofrezcan y comunicar las nuevas medidas '
                              'cuando se pongan en marcha.',
                              'Informar al personal sobre las medidas de cuidado que se ofrecen y cómo acceder a '
                              'ellas.'),
 'tv_cuidados_visitantes_informacion': ('tv_cuidados_visitantes',
                                        'no',
                                        'Cuando se definan los apoyos de cuidado para visitantes, informar sobre ellos '
                                        'antes de reservar o participar y explicar las condiciones de la actividad.',
                                        'Informar a visitantes, antes de reservar o participar, sobre los apoyos de '
                                        'cuidado disponibles y las condiciones de la actividad.'),
 'tv_proveedores_respuesta_vbg': ('weps_12',
                                  'si',
                                  'Comprobar si el protocolo escrito existente también permite actuar ante violencia '
                                  'de género, acoso, abuso o discriminación en la relación con proveedores; incluir '
                                  'los pasos que falten, sin crear un protocolo duplicado.',
                                  'Al elaborar el protocolo de la dimensión 5, incluir los pasos para actuar ante '
                                  'violencia de género, acoso, abuso o discriminación también en la relación con '
                                  'proveedores.'),
 'tv_opiniones_mejoras': ('weps_38',
                          'no',
                          'Si todavía no recoge opiniones de visitantes, empezar a recogerlas; utilizar la información '
                          'disponible para definir y poner en marcha mejoras de igualdad y no discriminación.',
                          'Utilizar las opiniones de visitantes para definir y poner en marcha mejoras que favorezcan '
                          'la igualdad de género y la no discriminación.'),
 'tv_politica_aprobada_difundida': ('weps_09',
                                    'no',
                                    'Una vez elaborada o adoptada la política de cero tolerancia, gestionar su '
                                    'aprobación y darla a conocer a quienes deben aplicarla.',
                                    'Gestionar la aprobación de la política de cero tolerancia y darla a conocer a las '
                                    'personas que deben aplicarla.'),
 'tv_prevencion_riesgos_laborales': ('tv_riesgos_laborales_genero',
                                     'no',
                                     'Una vez identificados los riesgos laborales, poner en marcha medidas de '
                                     'prevención que respondan a las necesidades de mujeres y hombres.',
                                     'Poner en marcha medidas que prevengan los riesgos laborales identificados y '
                                     'respondan a las necesidades de mujeres y hombres.')}
REVISED_ROUTE_TEXTS = ['Comenzar por las medidas de protección que faltan, indicadas en la dimensión 5. Buscar apoyo para ponerlas en '
 'marcha.',
 'Completar las respuestas pendientes para identificar las acciones que necesita la empresa u organización.',
 'Elegir una o dos de las acciones sugeridas, acordar quién las realizará y definir un plazo para comenzar.',
 'Revisar las etapas del plan de igualdad que aún necesitan confirmarse o completarse y mantener las demás medidas.',
 'Mantener las medidas que ya se realizan, conservar los documentos de respaldo y revisar los avances periódicamente.']
DEFAULT_KOBO_DATA_URL = SCREENING_SPEC['export']['data_url_xlsx']
ROUTE_LABELS = {
    'proteccion_prioritaria': 'Empezar por la protección',
    'completar_informacion': 'Completar las respuestas',
    'continuar_acompanamiento': 'Continuar el acompañamiento',
    'no_evaluable': 'Sin resultado V21',
}
ROUTE_TEXT = {
    'proteccion_prioritaria': 'Conviene empezar por las medidas básicas de protección y buscar apoyo para ponerlas en marcha.',
    'completar_informacion': 'Hace falta completar o confirmar algunas respuestas antes de decidir cómo continuar.',
    'continuar_acompanamiento': 'Revisar las acciones sugeridas y continuar el acompañamiento. El resultado orienta el acompañamiento y no determina por sí solo la incorporación a la Iniciativa.',
    'no_evaluable': 'Hace falta revisar o completar este registro para obtener un resultado con el diagnóstico V21.',
}
ROUTE_COLORS = {'proteccion_prioritaria':'#C2414A','completar_informacion':'#A16207',
                'continuar_acompanamiento':'#75449B','no_evaluable':'#64748B'}
CHART_CONFIG = {'displayModeBar':False,'staticPlot':True,'scrollZoom':False,'responsive':True}
STATUS_COLORS = {'yes':'#16815A','no':'#D97706','unknown':'#3B82F6','empty':'#D8DDE5'}
PLAN_DESCRIPTIONS = {
    'redactado': ('El plan está escrito', 'Existe un documento con objetivos, acciones y responsables para trabajar la igualdad de género.', 'el plan está escrito', 'si el plan está por escrito', 'Confirmar si existe el documento del plan y, si falta, prepararlo.'),
    'aprobado': ('El plan tiene aprobación interna', 'La dirección o la instancia responsable ha aprobado el plan para su aplicación.', 'el plan tiene aprobación interna', 'si el plan tiene aprobación interna', 'Confirmar la aprobación del plan y, si falta, gestionarla con la instancia responsable.'),
    'implementado': ('Las acciones del plan están en ejecución', 'La empresa está llevando a la práctica las acciones que contempla su Plan de Igualdad.', 'se están ejecutando las acciones del Plan de Igualdad', 'si las acciones del plan se están ejecutando', 'Confirmar qué acciones están en marcha y definir el inicio de las que siguen pendientes.'),
    'comunicado': ('El plan se ha dado a conocer', 'El personal y las personas que deben aplicar el plan conocen su contenido y sus responsabilidades.', 'el plan se ha dado a conocer a quienes deben aplicarlo', 'si el plan se ha comunicado a quienes deben aplicarlo', 'Confirmar a quiénes se ha comunicado el plan y completar la comunicación que haga falta.'),
}
RESPONSE_LABELS = {'si':'Sí','no':'No','ns':'No sabe / por verificar','sin_respuesta':'Sin respuesta',
                   'invalida':'Por verificar (valor no reconocido)','no_aplica':'No aplica','aplicabilidad_pendiente':'Actividad por confirmar'}


def text_value(value: Any) -> str:
    if value is None:
        return ''
    try:
        if isinstance(value, float) and math.isnan(value):
            return ''
    except (TypeError, ValueError):
        pass
    s = str(value)
    return '' if s.strip().lower() in {'nan','none','null','<na>','nat'} else s


def norm_text(value: Any) -> str:
    s = unicodedata.normalize('NFKD', text_value(value))
    s = ''.join(c for c in s if not unicodedata.combining(c))
    return re.sub(r'\s+', ' ', s).strip().lower()


def norm_id(value: Any) -> str:
    return re.sub('[^a-z0-9]+', '', norm_text(value))


def clean_col(value: Any) -> str:
    return re.sub(r'\s+', ' ', text_value(value).replace('\n',' ')).strip()


def canonical_field(value: Any) -> str:
    # Only the final group segment is a field. Never confuse weps_31 with
    # sc_peso_weps_31 or score_weps_31 through a substring match.
    return norm_text(re.split(r'[/\\.:]', clean_col(value))[-1])


class RecordFields:
    def __init__(self, record: Mapping[str, Any]):
        self.record = dict(record)
        self.by_name: dict[str, list[str]] = {}
        self.issues: list[str] = []
        for k in self.record:
            self.by_name.setdefault(canonical_field(k), []).append(k)

    def get(self, field: str, default: Any = None, aliases: Iterable[str] = ()) -> Any:
        candidates = [field] if field in self.record and norm_text(field)!=canonical_field(field) else self.by_name.get(canonical_field(field), [])
        if not candidates:
            for alias in [*aliases,SCREENING_SPEC.get('field_labels',{}).get(field,''),*SCREENING_SPEC.get('field_aliases',{}).get(field,[])]:
                if not alias:continue
                candidates = [k for k in self.record if norm_text(k) == norm_text(alias) or norm_text(str(k).rsplit('/',1)[-1]) == norm_text(alias)]
                if candidates:
                    break
        nonempty = [(k,self.record[k]) for k in candidates if text_value(self.record[k]).strip()]
        values = {text_value(v) for _,v in nonempty}
        if len(values) > 1:
            issue = f'Campo ambiguo: {field}'
            if issue not in self.issues:
                self.issues.append(issue)
            return default
        return nonempty[0][1] if nonempty else default

    def has(self, field: str) -> bool:
        return bool(self.by_name.get(canonical_field(field)))


def normalize_response(value: Any) -> str:
    # Numeric 0/1 and the former maturity scale are deliberately not recoded.
    value = norm_text(value)
    if value in {'si','yes'}: return 'si'
    if value in {'no'}: return 'no'
    if value in {'ns','no sabe','no sabe / por verificar','no sabe/por verificar','por verificar'}: return 'ns'
    return 'sin_respuesta' if not value else 'invalida'


def finite_number(value: Any) -> float | None:
    s = text_value(value).strip().replace(',','.')
    if not re.fullmatch(r'[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:[eE][+-]?\d+)?', s): return None
    n = float(s)
    return n if math.isfinite(n) else None


def classify_record(fields: RecordFields) -> str:
    marker = text_value(fields.get('sc_version_modelo')).strip()
    if marker:
        return 'v21' if marker == MODEL_VERSION else 'otra_version'
    # A historical export may contain empty columns for new questions. Require
    # actual V21-only responses, not mere column presence. Never guess V18 scores.
    signature = ('tv_cuidados_visitantes','tv_cuidados_visitantes_informacion',
                 'tv_seleccion_competencias','tv_politica_aprobada_difundida',
                 'tv_revision_ascensos_sexo','tv_opiniones_mejoras')
    if any(normalize_response(fields.get(n)) in {'si','no'} for n in signature) and all(normalize_response(fields.get(g)) in {'si','no'} for g in PROFILE_FIELDS):
        return 'v21_sin_marca'
    return 'historico_o_no_identificado'


def multiple_selection(fields: RecordFields, field: str, options: Mapping[str,str]) -> dict[str,Any]:
    """Read combined or expanded Kobo select_multiple exports, preserving conflicts."""
    raw = fields.get(field)
    supplied = bool(text_value(raw).strip()) if not isinstance(raw,(list,tuple)) else bool(raw)
    aliases = {norm_text(label): code for code,label in options.items()}
    aliases.update({norm_text(code):code for code in options})
    unknown = []
    selected = set()
    if supplied:
        if isinstance(raw,(list,tuple)):
            parts = list(raw)
        else:
            value = text_value(raw).strip()
            if value.startswith('['):
                try:
                    decoded = json.loads(value)
                    parts = decoded if isinstance(decoded,list) else [value]
                except ValueError:
                    parts = [value]
            elif norm_text(value) in aliases:
                parts = [value]
            elif re.search('[;,|]',value):
                parts = re.split('[;,|]',value)
            elif all(token in options for token in value.split()):
                parts = value.split()
            else:
                # Label exports can combine labels with spaces; consume known
                # whole labels, longest first, without guessing stages.
                remaining = norm_text(value)
                parts = []
                for label in sorted(aliases,key=len,reverse=True):
                    pattern = r'(?<!\w)'+re.escape(label)+r'(?!\w)'
                    if re.search(pattern,remaining):
                        parts.append(aliases[label]);remaining=re.sub(pattern,' ',remaining)
                if remaining.strip():unknown.append(remaining.strip())
        for part in parts:
            code=aliases.get(norm_text(part))
            if code:selected.add(code)
            elif text_value(part).strip():unknown.append(text_value(part))
    expanded={}
    for key,value in fields.record.items():
        normalized=str(key).replace('\\','/').rstrip('/')
        bits=normalized.split('/')
        code=bits[-1]
        if len(bits)<2 or norm_text(bits[-2])!=norm_text(field) or code not in options:continue
        v=norm_text(value)
        if v in {'1','1.0','true','si','yes'}:expanded[code]=True
        elif v in {'0','0.0','false','no',''}:expanded[code]=False
        else:unknown.append(code+' (valor expandido no reconocido)')
    expanded_selected={k for k,v in expanded.items() if v}
    conflict=bool(supplied and expanded and any((code in selected)!=flag for code,flag in expanded.items()))
    if not supplied and expanded:selected=expanded_selected
    return {'selected':selected,'present':supplied or bool(expanded),'unknown':unknown,'conflict':conflict}


def plan_diagnostic(fields: RecordFields) -> dict[str,Any]:
    response=normalize_response(fields.get('weps_31'))
    active=response=='si'
    selection=multiple_selection(fields,'tv_plan_etapas',SCREENING_SPEC['plan_options']) if active else {'selected':set(),'present':False,'unknown':[],'conflict':False}
    selected=selection['selected']
    invalid=bool(selection['unknown'] or selection['conflict'])
    pending=response not in {'si','no'} or (active and not selected)
    confirmed=[code for code,_,_ in PLAN_STAGES if code in selected] if active else []
    advances=[positive for code,positive,_ in PLAN_STAGES if code in confirmed]
    actions=[action.strip() for code,_,action in PLAN_STAGES if code not in selected] if active else ([PLAN_NO_ACTION] if response=='no' else [])
    state=PLAN_STATE.get(response,PLAN_STATE['unknown'])
    return {**selection,'active':active,'response':response,'pending':int(pending),'invalid':invalid,
            'confirmed':confirmed,'count':len(confirmed),'advances':advances,'actions':actions,'state_text':state,
            'kobo_advances':''.join('• '+positive+' ' for code,positive,_ in PLAN_STAGES if code in confirmed),
            'kobo_actions':(''.join('• '+action+' ' for code,_,action in PLAN_STAGES if code not in selected) if active else (PLAN_NO_ACTION if response=='no' else ''))}


def resolve_source_url(configured: str='') -> str:
    """Migrate only the obsolete export explicitly supplied with this project."""
    url=text_value(configured).strip()
    return DEFAULT_KOBO_DATA_URL if not url or url in SCREENING_SPEC['legacy_export_urls'] else url


def calculate_screening(record: Mapping[str, Any]) -> dict[str, Any]:
    """Recalculate V21 from raw responses; compare against exported Kobo fields.
    Missing answers contribute zero earned points, not a reduced denominator.
    Zero-weight questions remain descriptive; no new eligibility thresholds.
    """
    f=RecordFields(record); classification=classify_record(f)
    issues=[]; notices=[]
    if classification=='v21_sin_marca': notices.append('Identificado por respuestas exclusivas V21; se recomienda exportar la marca del modelo.')
    consent=normalize_response(f.get('consentimiento'))
    profile={g:normalize_response(f.get(g)) for g in PROFILE_FIELDS}
    raw_activity=norm_text(f.get('actividad_turistica'))
    activity=next((k for k,v in SCREENING_SPEC['activity_options'].items() if raw_activity in {norm_text(k),norm_text(v)}),'')
    compatible=classification in {'v21','v21_sin_marca'}
    if not compatible: issues.append('Versión anterior o no identificada: no se recalcula ni mezcla con V21.')
    if consent!='si': issues.append('Consentimiento no afirmativo o ausente.')
    missing_profile=[g for g,v in profile.items() if v not in {'si','no'}]
    if not activity: missing_profile.append('actividad_turistica')
    if missing_profile: issues.append('Falta información sobre la actividad de la empresa: '+', '.join(missing_profile))
    expected={'sc_version_modelo':MODEL_VERSION,'sc_tipo_diagnostico':'practicas_declaradas_91'}
    practices=[]
    def answer(name): return normalize_response(f.get(name))
    for q in QUESTIONS:
        name=q['name'];gate=q['gate']; any_gates=q['gates_any']
        if q['activity_gate']: applies=(activity==q['activity_gate']) if activity else None
        elif any_gates: applies=True if any(profile[g]=='si' for g in any_gates) else (False if all(profile[g]=='no' for g in any_gates) else None)
        else: applies=(profile[gate]=='si') if gate and profile[gate] in {'si','no'} else (None if gate else True)
        raw_response=answer(name); response=raw_response; derived=False
        parent={'tv_politica_aprobada_difundida':'weps_09','tv_prevencion_riesgos_laborales':'tv_riesgos_laborales_genero'}.get(name)
        if parent and answer(parent)=='no':
            response='no'; derived=True
            if raw_response=='si' and applies is True: issues.append('Respuesta subordinada incompatible con '+parent)
        if applies is True and response=='invalida': issues.append('Respuesta no reconocida: '+name)
        status=response if applies is True else ('no_aplica' if applies is False else 'aplicabilidad_pendiente')
        action=''
        if applies is True:
            if response=='no':
                action=REVISED_MESSAGES[name]['acciones']
                if name in CONDITIONAL_ACTIONS:
                    parent_name,parent_value,when_true,when_false=CONDITIONAL_ACTIONS[name]
                    action=when_true if answer(parent_name)==parent_value else when_false
            elif response not in {'si','no'}:
                action=REVISED_MESSAGES[name]['verificar']
        practices.append({**q,'applies':applies,'raw_response':raw_response,'response':response,'derived':derived,'status':status,'finding':q['positive'] if applies is True and response=='si' else '', 'next_action':action})
        expected['sc_peso_'+name]=q['weight'];expected['sc_aplica_'+name]=int(applies is True)
    # Compatibility-only aliases in XLSForm, excluded from the scoring list.
    expected['sc_peso_weps_01']=3;expected['sc_aplica_weps_01']=int(profile['emplea_personal']=='si')
    by_name={p['name']:p for p in practices}
    def effective(name):
        p=by_name[name]
        return p['response'] if p['response'] in {'si','no'} else ''
    def both(a,b):
        vals=(answer(a),answer(b))
        return 'no' if 'no' in vals else ('si' if vals==('si','si') else '')
    expected.update({'sc_res_weps_38':both('weps_38','tv_opiniones_mejoras'),
                     'sc_res_weps_09':both('weps_09','tv_politica_aprobada_difundida'),
                     'sc_res_weps_01':effective('tv_seleccion_competencias'),
                     'weps_01':effective('tv_seleccion_competencias'),
                     'sc_res_tv_riesgos_laborales_genero':both('tv_riesgos_laborales_genero','tv_prevencion_riesgos_laborales'),
                     'sc_res_tv_politica_aprobada_difundida':effective('tv_politica_aprobada_difundida'),
                     'sc_res_tv_prevencion_riesgos_laborales':effective('tv_prevencion_riesgos_laborales'),
                     'tv_plan_vigente':effective('weps_31')})
    dim_results=[]
    for d in DIMENSIONS:
        items=[p for p in practices if p['dim']==d['id'] and p['applies'] is True]
        known=[p for p in items if p['response'] in {'si','no'}]
        yes=[p for p in items if p['response']=='si'];no=[p for p in items if p['response']=='no'];unknown=[p for p in items if p['response'] not in {'si','no'}]
        aw=sum(p['weight'] for p in items);kw=sum(p['weight'] for p in known);yw=sum(p['weight'] for p in yes)
        dim_results.append({**d,'app_weight':aw,'known_weight':kw,'yes_weight':yw,'score':100*yw/aw if aw else None,'coverage':100*kw/aw if aw else None,
            'applicable':len(items),'yes':len(yes),'no':len(no),'unknown':len(unknown),'advances':[p['finding'] for p in yes],'actions':[p['next_action'] for p in no],'verify':[p['next_action'] for p in unknown]})
        prefix=f"sc_d{d['id']:02d}_"
        expected.update({'sc_peso_d'+f"{d['id']:02d}":d['weight'],prefix+'peso_aplicable':aw,prefix+'peso_conocido':kw,prefix+'peso_si':yw,prefix+'puntaje':100*yw/aw if aw else None,prefix+'cobertura':100*kw/aw if aw else None,prefix+'aplicables':len(items),prefix+'si':len(yes),prefix+'no':len(no),prefix+'por_verificar':len(unknown),prefix+'pendientes':len(no)+len(unknown)})
    aw=sum(d['app_weight'] for d in dim_results);kw=sum(d['known_weight'] for d in dim_results);yw=sum(d['yes_weight'] for d in dim_results)
    score=100*yw/aw if aw else None;coverage=100*kw/aw if aw else None
    plan=plan_diagnostic(f)
    if plan['invalid']: issues.append('Selección de etapas del plan inconsistente o no reconocida; verificar en Kobo.')
    # Kobo uses the combined policy condition only for priority protection, not the points.
    critical=[expected['sc_res_weps_09'],*[answer(n) for n in ('weps_12','weps_15','weps_16')]]
    critical_no=critical.count('no');critical_pending=sum(v not in {'si','no'} for v in critical)
    totals={s:sum(d[key] for d in dim_results) for s,key in [('aplicables','applicable'),('si','yes'),('no','no'),('por_verificar','unknown')]}
    route='proteccion_prioritaria' if critical_no else ('completar_informacion' if critical_pending or totals['por_verificar'] or plan['pending'] else 'continuar_acompanamiento')
    expected.update({'sc_total_'+k:v for k,v in totals.items()})
    expected.update({'sc_indice_global':score,'sc_cobertura_global':coverage,'sc_criticos_no':critical_no,'sc_criticos_pendientes':critical_pending,'sc_peso_dim_aplicable':aw,'sc_peso_dim_conocida':kw,'sc_total_puntos_obtenidos':yw,'sc_ruta':route,'sc_plan_otra_herramienta':0,'sc_plan_verificacion_pendiente':plan['pending'],'sc_plan_etapas_confirmadas':plan['count'],'sc_plan_avances':plan['kobo_advances'],'sc_plan_acciones':plan['kobo_actions'],'sc_plan_estado_texto':plan['state_text']})
    def bullets(items): return ''.join('• '+item+' ' for item in items)
    for d in dim_results:
        prefix=f"sc_d{d['id']:02d}_"
        expected.update({prefix+'avances':bullets(d['advances']),prefix+'acciones':bullets(d['actions']),prefix+'verificar':bullets(d['verify']),prefix+'resultado':('Este tema no corresponde a la actividad de la empresa u organización.' if not d['app_weight'] else ('Aún no hay información suficiente para mostrar el resultado.' if not d['known_weight'] else f"{math.floor(d['score']+.5)}% de avance. {d['yes_weight']:g} de {d['app_weight']:g} puntos posibles."))})
    route_text=REVISED_ROUTE_TEXTS[0] if route=='proteccion_prioritaria' else (REVISED_ROUTE_TEXTS[1] if route=='completar_informacion' else (REVISED_ROUTE_TEXTS[2] if totals['no'] else (REVISED_ROUTE_TEXTS[3] if plan['active'] and plan['kobo_actions'] else REVISED_ROUTE_TEXTS[4])))
    expected['sc_ruta_texto']=route_text
    expected['sc_global_texto']=f"{math.floor(score+.5)}% de avance. {yw:g} de {aw:g} puntos posibles." if kw else 'Aún no hay información suficiente para mostrar el resultado.'
    differences=[];text_differences=[];checked=0
    def difference(field,actual,wanted):
        target=text_differences if field.endswith(('_avances','_acciones','_verificar','_resultado','_texto')) and isinstance(wanted,str) else differences
        target.append({'Campo':field,'Kobo':actual,'Recalculado':wanted})
    evaluable=compatible and consent=='si' and not missing_profile and not f.issues
    if evaluable:
        for field,wanted in expected.items():
            if not f.has(field) and f.get(field) is None:continue
            raw=f.get(field)
            if not text_value(raw).strip():
                if wanted is not None and wanted!='': difference(field,'(vacío)',wanted)
                continue
            checked+=1
            actual=text_value(raw) if isinstance(wanted,str) else finite_number(raw)
            if field=='sc_plan_estado_texto' and isinstance(actual,str): actual=re.sub(r'\b([0-4])\.0(?= de 4\.)',r'\1',actual)
            ok=(actual.strip()==wanted.strip() if isinstance(wanted,str) else actual is not None and wanted is not None and math.isclose(actual,wanted,rel_tol=1e-9,abs_tol=.0001))
            if not ok: difference(field,text_value(raw),wanted)
    issues.extend(f.issues)
    if f.issues: evaluable=False
    if not evaluable: score=None;coverage=None;route='no_evaluable'
    # Do not publish an apparent zero when no positive-weight answers are known.
    # Keep the exact exported arithmetic in expected_fields for quality checks.
    if not kw: score=None
    for d in dim_results:
        if not d['known_weight'] or not evaluable: d['score']=None
    return {'classification':classification,'evaluable':evaluable,'score':score,'coverage':coverage,'points':yw,'applicable_points':aw,'known_points':kw,'route':route,'route_label':ROUTE_LABELS[route],'route_text':route_text if evaluable else ROUTE_TEXT['no_evaluable'],
            'dimensions':dim_results,'practices':practices,'plan':plan,'totals':totals,'critical_no':critical_no,'critical_pending':critical_pending,'issues':issues,'notices':notices,'differences':differences,'text_differences':text_differences,'checked_fields':checked,'expected_fields':expected,'thresholds':{},'provisional':coverage is None or coverage<100 or bool(totals['por_verificar']) or bool(plan['pending']) or bool(issues) or bool(differences)}


def company_name(record: Mapping[str, Any]) -> str:
    f=RecordFields(record)
    return text_value(f.get('nombre_legal',aliases=['Nombre legal de la empresa','Nombre legal de la organización'])).strip()


def company_key(record: Mapping[str, Any]) -> str:
    f=RecordFields(record);ruc=re.sub(r'\D','',text_value(f.get('ruc',aliases=['Número de RUC'])))
    if len(ruc)==13: return 'ruc:'+ruc
    return 'nombre:'+norm_text(company_name(record)) if company_name(record) else ''


def record_date(record: Mapping[str, Any]) -> datetime:
    f=RecordFields(record)
    for field in ['_submission_time','end','fecha_registro','today','start']:
        s=text_value(f.get(field)).strip()
        if not s: continue
        try:
            if re.fullmatch(r'\d+(?:\.\d+)?',s) and 20000<=float(s)<=60000:
                return (datetime(1899,12,30,tzinfo=timezone.utc)+timedelta(days=float(s)))
            dt=datetime.fromisoformat(s.replace('Z','+00:00'))
            return dt.replace(tzinfo=ZoneInfo('America/Guayaquil')) if dt.tzinfo is None else dt
        except (ValueError,TypeError,OverflowError): pass
    return datetime.min.replace(tzinfo=timezone.utc)


def date_display(record: Mapping[str, Any]) -> str:
    d=record_date(record)
    return d.astimezone(ZoneInfo('America/Guayaquil')).strftime('%d/%m/%Y') if d.year>1 else 'Sin fecha'


def latest_records(records: list[dict[str,Any]]) -> list[dict[str,Any]]:
    # Identity uses RUC first, not just display names. Never double-count updates.
    groups={}
    for i,row in enumerate(records):
        key=company_key(row)
        if not key: continue
        previous=groups.get(key)
        if previous is None or (record_date(row),i) >= previous[:2]: groups[key]=(record_date(row),i,row)
    return [x[2] for x in groups.values()]


def model_signature(result: dict[str,Any]) -> str:
    payload={'dims':[(d['id'],d['weight']) for d in result['dimensions']],
             'questions':[(p['name'],p['weight']) for p in result['practices']], 'thresholds':result['thresholds']}
    return hashlib.sha256(json.dumps(payload,sort_keys=True).encode()).hexdigest()[:12]


def analyze_latest(records: list[dict[str,Any]]) -> list[dict[str,Any]]:
    entries=[{'record':r,'result':calculate_screening(r),'company':company_name(r),'key':company_key(r)} for r in latest_records(records)]
    by_key={}
    for record in records:
        if company_key(record): by_key.setdefault(company_key(record),[]).append(record)
    for entry in entries:
        current=entry['result']; entry['baseline']=None
        if not current['evaluable'] or current['provisional'] or record_date(entry['record']).year==1:continue
        current_scope={p['name'] for p in current['practices'] if p['applies'] is True and p['weight']>0}
        for old_record in sorted(by_key.get(entry['key'],[]),key=record_date):
            if record_date(old_record).year==1 or record_date(old_record)>=record_date(entry['record']):continue
            baseline=calculate_screening(old_record)
            if baseline['evaluable'] and not baseline['provisional'] and baseline['score'] is not None and current_scope=={p['name'] for p in baseline['practices'] if p['applies'] is True and p['weight']>0}:
                entry['baseline']={'score':baseline['score'],'date':date_display(old_record),'dimensions':baseline['dimensions']};break
    return entries


def summarize(entries: list[dict[str,Any]]) -> dict[str,Any]:
    valid=[e for e in entries if e['result']['evaluable']]
    signatures={model_signature(e['result']) for e in valid}
    same_model=len(signatures)<=1
    def avg(values):
        values=[v for v in values if v is not None]
        return sum(values)/len(values) if values else None
    return {'companies':len(valid),'evaluable':valid,'same_parameters':same_model,
            'score':avg([e['result']['score'] for e in valid]) if same_model else None,
            'coverage':avg([e['result']['coverage'] for e in valid]) if same_model else None,
            'scores_n':sum(e['result']['score'] is not None for e in valid),
            'dimensions':[{'id':d['id'],'title':d['title'],
                           'score':avg([e['result']['dimensions'][d['id']-1]['score'] for e in valid]) if same_model else None,
                           'coverage':avg([e['result']['dimensions'][d['id']-1]['coverage'] for e in valid]) if same_model else None,
                           'companies':sum(e['result']['dimensions'][d['id']-1]['score'] is not None for e in valid)} for d in DIMENSIONS],
            'routes':dict(Counter(e['result']['route'] for e in valid)),
            'discrepancies':sum(bool(e['result']['differences']) for e in valid)}


DIMENSION_SHORT_LABELS = {
    1:('Gobernanza y','liderazgo'), 2:('Cuidados y','bienestar'),
    3:('Cadena de valor','y territorio'), 4:('Experiencias','turísticas con igualdad'),
    5:('Prevención de violencia,','acoso y discriminación'), 6:('Igualdad','laboral'),
}


def profile_row(label: str, summary: dict[str,Any], total: bool=False) -> dict[str,Any]:
    return {'label':label,'companies':summary['companies'],'dimensions':summary['dimensions'],
            'score':summary['score'],'scores_n':summary['scores_n'],'total':total}


def province_profiles(entries: list[dict[str,Any]]) -> list[dict[str,Any]]:
    """Equal company means, including known zeroes; never mix parameter sets."""
    summary=summarize(entries)
    if not summary['evaluable'] or not summary['same_parameters']:return []
    groups={}
    for entry in summary['evaluable']:
        groups.setdefault(province_label(entry['record']),[]).append(entry)
    rows=[profile_row(name,summarize(group)) for name,group in sorted(groups.items())]
    return rows+[profile_row('Promedio general',summary,total=True)]


def profile_csv_rows(rows: list[dict[str,Any]], label_title: str='Provincia') -> list[dict[str,Any]]:
    return [{label_title:r['label'],'Empresas':r['companies'],
             **{f"D{d['id']}. {d['title']} (%)":d['score'] for d in r['dimensions']},
             'Resultado general (%)':r['score']} for r in rows]


def credentials_match(record: Mapping[str,Any], typed_code: str, override: str='') -> bool:
    f=RecordFields(record)
    # Codes preserve case, punctuation and spaces. No match against RUC, telephone,
    # _id, arbitrary values or historical scores. Configured alias is explicit.
    if override and norm_id(canonical_field(override)) in {'id','uuid','index','instanceid','ruc','nombrelegal','contactotelefono','contactocorreo','submissionid'}:
        return False
    raw=f.get(override or 'CLAVE',aliases=[] if override else [SCREENING_SPEC['access_label']])
    stored=text_value(raw)
    if not stored or not typed_code or f.issues: return False
    a=unicodedata.normalize('NFC',stored).encode('utf-8');b=unicodedata.normalize('NFC',typed_code).encode('utf-8')
    return hmac.compare_digest(a,b)


def admin_password_matches(typed: str, expected: str) -> bool:
    return bool(typed and expected) and hmac.compare_digest(typed.encode(),expected.encode())


def csv_safe(value: Any) -> str:
    value=text_value(value)
    return "'"+value if value.lstrip().startswith(('=','+','-','@','\t','\r')) else value


def csv_bytes(rows: list[dict[str,Any]]) -> bytes:
    if not rows: return b''
    out=io.StringIO(newline='');writer=csv.DictWriter(out,fieldnames=list(rows[0]),delimiter=';')
    writer.writeheader();writer.writerows({k:csv_safe(v) for k,v in row.items()} for row in rows)
    return out.getvalue().encode('utf-8-sig')


def percent(value: float|None) -> str:
    return 'Sin información' if value is None else f'{math.floor(value+0.5)} %'


def join_words(items: Iterable[str]) -> str:
    values=list(items)
    return values[0] if len(values)==1 else (', '.join(values[:-1])+' y '+values[-1] if values else '')


def quote_survey(value: Any) -> str:
    return '"'+text_value(value).strip()+'"'


def diagnostic_reading(result: dict[str,Any]) -> dict[str,str]:
    t=result['totals']
    summary=f"La empresa cuenta con {t['si']} de las {t['aplicables']} medidas o aspectos evaluados. Hay {t['no']} pendientes de realizar o completar y {t['por_verificar']} por confirmar."
    if result['score'] is not None: summary+=f" Resultado general: {percent(result['score'])} ({result['points']} de {result['applicable_points']} puntos posibles)."
    route=result['route'];title=ROUTE_LABELS[route];action=result['route_text']
    information='El diagnóstico orienta el acompañamiento. No constituye certificación ni determina por sí solo la incorporación a Turismo Violeta.'
    if t['por_verificar']:information+=' Hay respuestas pendientes; los puntos no confirmados no reducen el total de puntos posibles.'
    return {'summary':summary,'title':title,'action':action,'information':information}


def plan_presentation(result: dict[str,Any]) -> dict[str,Any]:
    plan=result['plan'];intro='El diagnóstico distingue la existencia de un Plan de Igualdad vigente de sus etapas de avance. Las etapas no suman puntos adicionales.'
    if not plan['active']:
        summary=plan['state_text']+(' Acción sugerida: '+PLAN_NO_ACTION if plan['response']=='no' else '')
        return {'intro':intro,'summary':summary,'aspects':[],'pending':bool(plan['pending'])}
    aspects=[{'code':code,'title':PLAN_DESCRIPTIONS[code][0],'meaning':PLAN_DESCRIPTIONS[code][1],'selected':code in plan['confirmed'],'next_action':next(action for stage,_,action in PLAN_STAGES if stage==code) if code not in plan['confirmed'] else ''} for code,_,_ in PLAN_STAGES]
    return {'intro':intro,'summary':plan['state_text']+(' Revisar las opciones seleccionadas.' if plan['invalid'] else ''),'aspects':aspects,'pending':bool(plan['pending'] or plan['invalid'])}


def question_analysis(practice: dict[str,Any], dimension: dict[str,Any]) -> dict[str,Any]:
    if practice['applies'] is not True:
        comment='Esta pregunta no corresponde a la actividad de la empresa u organización y no afecta su resultado.' if practice['applies'] is False else 'Hace falta completar la información sobre la actividad de la empresa para saber si esta pregunta le corresponde.'
    elif practice['response']=='si':
        comment=practice['finding']
    elif practice['response']=='no':
        comment='Acción sugerida: '+practice['next_action']
    else:
        comment=practice['next_action']
    if practice.get('derived') and practice['applies'] is True:
        comment=('Primero es necesario contar con una política de cero tolerancia. ' if practice['name']=='tv_politica_aprobada_difundida' else 'Primero es necesario identificar los riesgos laborales. ')+comment
    if practice['weight']==0: comment+=' Esta pregunta aporta información, pero no suma puntos.'
    label=RESPONSE_LABELS[practice['status']]
    if practice.get('derived') and practice['applies'] is True: label='Pendiente de la medida anterior'
    return {'comment':comment,'response_label':label}


def plan_rows(result: dict[str,Any]) -> list[dict[str,Any]]:
    rows=[];dimensions={d['id']:d for d in result['dimensions']}
    for p in result['practices']:
        rows.append({'Dimensión':p['dimension'],'Código metodológico':p['source_item'],'Pregunta':p['name'],'Medida evaluada':p['question'],'Estado':question_analysis(p,dimensions[p['dim']])['response_label'], 'Puntos de referencia':p['weight'],'Puntos posibles':p['weight'] if p['applies'] is True else 0,'Puntos obtenidos':p['weight'] if p['applies'] is True and p['response']=='si' else 0,'Avance':p['finding'],'Acción sugerida':p['next_action'] if p['response']!='si' else '', 'Módulo Bitácora':p['dim'],'WEP principal':p['wep'],'WEP vinculados':p['secondary'],'Objetivo del plan':p['objective'],'Alcance de medición':p['limit'],'Comentario sobre la respuesta':question_analysis(p,dimensions[p['dim']])['comment']})
    if result['plan']['active']:
        for code,positive,action in PLAN_STAGES:
            confirmed=code in result['plan']['confirmed']
            rows.append({**{k:'' for k in rows[0]},'Dimensión':DIMENSIONS[0]['title'],'Código metodológico':'P1b','Pregunta':'tv_plan_etapas/'+code,'Medida evaluada':positive,'Estado':'Indicado en la encuesta' if confirmed else 'Por confirmar o completar','Puntos de referencia':0,'Puntos posibles':0,'Puntos obtenidos':0,'Avance':positive if confirmed else '','Acción sugerida':'' if confirmed else action.strip(),'Módulo Bitácora':1,'WEP principal':1,'WEP vinculados':'7','Objetivo del plan':QUESTION_MAP['weps_31']['objective'],'Alcance de medición':'Información descriptiva sin puntuación adicional.'})
    return rows


def score_svg(score: float|None, title: str) -> str:
    """Standalone, printable chart for the downloaded HTML report."""
    esc=lambda value:html.escape(text_value(value))
    known=score is not None and math.isfinite(score)
    base='#EEE5F5' if known else STATUS_COLORS['empty']
    ring=f'<circle cx="60" cy="60" r="43" fill="none" stroke="{base}" stroke-width="13"/>'
    if known:
        ring+=f'<circle cx="60" cy="60" r="43" fill="none" stroke="#75449B" stroke-width="13" pathLength="100" stroke-dasharray="{score:g} {100-score:g}" transform="rotate(-90 60 60)"/>'
        center=f'<text x="60" y="65" text-anchor="middle" font-size="17" fill="#253346">{esc(percent(score))}</text>'
    else:
        center='<text x="60" y="58" text-anchor="middle" font-size="10" fill="#62586D">Sin</text><text x="60" y="72" text-anchor="middle" font-size="10" fill="#62586D">información</text>'
    return f'<figure class="tv-donut"><svg viewBox="0 0 120 120" width="190" height="190" role="img" aria-label="{esc(title)}: {esc(percent(score))}">{ring}{center}</svg><figcaption>{esc(title)}</figcaption></figure>'


def radar_svg(dimensions: list[dict[str,Any]]) -> str:
    """Self-contained radar for printing; missing values remain gaps."""
    esc=lambda value:html.escape(text_value(value))
    cx,cy,radius=380,235,150
    def point(index,value):
        angle=math.radians(-90+index*60)
        return cx+radius*value/100*math.cos(angle),cy+radius*value/100*math.sin(angle)
    def coordinates(points):return ' '.join(f'{x:.2f},{y:.2f}' for x,y in points)
    parts=['<figure class="tv-radar"><svg viewBox="0 0 760 470" role="img" aria-label="Perfil de las seis dimensiones, escala de 0 a 100"><title>Perfil de las seis dimensiones</title><desc>Los espacios sin punto indican una dimensión sin resultado. Los porcentajes se muestran redondeados.</desc>']
    for value in range(20,101,20):
        parts.append(f'<polygon points="{coordinates([point(i,value) for i in range(6)])}" fill="none" stroke="#D8DDE5" stroke-dasharray="4 4"/>')
        parts.append(f'<text x="372" y="{cy-radius*value/100+4:g}" text-anchor="end" font-size="11" fill="#62586D">{value}</text>')
    for i,d in enumerate(dimensions):
        x,y=point(i,100);lx,ly=point(i,132)
        anchor='start' if lx>cx+1 else ('end' if lx<cx-1 else 'middle')
        parts.append(f'<line x1="{cx}" y1="{cy}" x2="{x:.2f}" y2="{y:.2f}" stroke="#D8DDE5"/>')
        first,second=DIMENSION_SHORT_LABELS[d['id']]
        parts.append(f'<text x="{lx:.2f}" y="{ly-7:.2f}" text-anchor="{anchor}" font-size="14" fill="#253346"><tspan x="{lx:.2f}">D{d["id"]}. {esc(first)}</tspan><tspan x="{lx:.2f}" dy="18">{esc(second)}</tspan></text>')
    complete=all(d['score'] is not None for d in dimensions)
    if complete:
        parts.append(f'<polygon points="{coordinates([point(i,d["score"]) for i,d in enumerate(dimensions)])}" fill="#75449B" fill-opacity="0.14" stroke="#75449B" stroke-width="3"/>')
    else:
        for i,d in enumerate(dimensions):
            j=(i+1)%len(dimensions)
            if d['score'] is not None and dimensions[j]['score'] is not None:
                parts.append(f'<polyline points="{coordinates([point(i,d["score"]),point(j,dimensions[j]["score"])])}" fill="none" stroke="#75449B" stroke-width="3"/>')
    for i,d in enumerate(dimensions):
        if d['score'] is not None:
            x,y=point(i,d['score'])
            parts.append(f'<circle cx="{x:.2f}" cy="{y:.2f}" r="5" fill="#75449B"><title>{esc(d["title"])}: {esc(percent(d["score"]))}</title></circle>')
    if not any(d['score'] is not None for d in dimensions):
        parts.append('<text x="380" y="240" text-anchor="middle" fill="#62586D" font-size="16">Sin información</text>')
    return ''.join(parts)+'</svg><figcaption>Cuanto más lejos del centro, mayor es el avance en esa dimensión.</figcaption></figure>'


PROFILE_CSS = '''
.tv-profile-wrap{overflow-x:auto;margin:16px 0;border:1px solid #BDD2DC;border-radius:8px;background:#fff;color:#253346}
.tv-profile-table{width:100%;min-width:960px;border-collapse:collapse;font:14px/1.4 sans-serif;margin:0}
.tv-profile-table caption{text-align:left;font-weight:650;padding:13px 15px;color:#253346;background:#F5F9FB}
.tv-profile-table th,.tv-profile-table td{border:1px solid #D3DEE3;padding:11px 9px;text-align:center;vertical-align:middle;color:#253346}
.tv-profile-table thead th{background:#D5EAF3;color:#164B62;font-weight:700}
.tv-profile-table thead th span{display:block;font-size:12px;line-height:1.4;font-weight:500;margin-top:4px}
.tv-profile-table tbody th{text-align:left;background:#F5F9FB;min-width:155px;overflow-wrap:anywhere}
.tv-profile-table .tv-profile-total th,.tv-profile-table .tv-profile-total td{font-weight:750;border-top:3px solid #7DA7B9}
.tv-profile-table .tv-profile-general{border-left:3px solid #7DA7B9;font-weight:700}
.tv-profile-key{font:13px/1.6 sans-serif;color:#62586D;margin:10px 0 18px}
.tv-profile-key span{display:inline-block;padding:3px 9px;margin:0 4px 5px 0;border-radius:4px;color:#253346}
.tv-radar{max-width:760px;margin:16px auto;text-align:center;font:13px/1.5 sans-serif;color:#62586D;break-inside:avoid}.tv-radar svg{width:100%;height:auto}
@media print{.tv-profile-wrap{overflow:visible}.tv-profile-table{min-width:0;font-size:10px}.tv-profile-table th,.tv-profile-table td{padding:6px}.tv-profile-table tbody th{min-width:0}.tv-radar{max-width:650px}}
'''


def profile_color(score: float|None) -> str:
    if score is None:return '#E9EDF2'
    anchors=[(0,(245,237,252)),(50,(215,187,237)),(100,(164,115,205))]
    left,right=anchors[:2] if score<=50 else anchors[1:]
    t=max(0,min(1,(score-left[0])/(right[0]-left[0])))
    return '#'+''.join(f'{round(a+(b-a)*t):02X}' for a,b in zip(left[1],right[1]))


def score_matrix_html(rows: list[dict[str,Any]], label_title: str='Provincia', title: str='Resultados por provincia y dimensión') -> str:
    esc=lambda value:html.escape(text_value(value))
    headings=''.join(f'<th scope="col" title="{esc(d["title"])}">D{d["id"]}<span>{esc(" ".join(DIMENSION_SHORT_LABELS[d["id"]]))}</span></th>' for d in DIMENSIONS)
    body=[]
    def cell(value,n,general=False):
        content=esc(percent(value)) if value is not None else 'Sin dato'
        return '<td'+(' class="tv-profile-general"' if general else '')+' style="background:'+profile_color(value)+'" title="'+str(n)+' empresas con resultado">'+content+'</td>'
    for row in rows:
        cells=''.join(cell(d['score'],d.get('companies',row['companies'])) for d in row['dimensions'])
        body.append('<tr'+(' class="tv-profile-total"' if row.get('total') else '')+'><th scope="row">'+esc(row['label'])+'</th><td>'+str(row['companies'])+'</td>'+cells+cell(row['score'],row['scores_n'],True)+'</tr>')
    legend='<div class="tv-profile-key"><span style="background:#F5EDFC">0 % · Menor avance</span><span style="background:#D7BBED">50 %</span><span style="background:#A473CD">100 % · Mayor avance</span><span style="background:#E9EDF2">Sin dato</span><br>'+' · '.join(f'D{d["id"]}: {esc(d["title"])}' for d in DIMENSIONS)+'</div>'
    return '<div class="tv-profile-wrap"><table class="tv-profile-table"><caption>'+esc(title)+'</caption><thead><tr><th scope="col">'+esc(label_title)+'</th><th scope="col">Empresas</th>'+headings+'<th scope="col" class="tv-profile-general">Resultado general</th></tr></thead><tbody>'+''.join(body)+'</tbody></table></div>'+legend


QUESTIONS_TABLE_CSS = '''
.tv-questions-wrap{border:1px solid #DDD6E5;border-radius:10px;overflow:hidden;margin:14px 0 22px;background:#FFFFFF;color:#253346}
.tv-questions-table{width:100%;table-layout:fixed;border-collapse:collapse;margin:0;font-size:14px;line-height:1.55}
.tv-questions-table th{background:#F3EDF8;color:#542778;font-weight:650;text-align:left;padding:12px 14px;border:0;border-bottom:1px solid #DDD6E5}
.tv-questions-table td{vertical-align:top;text-align:left;padding:13px 14px;border:0;white-space:normal;overflow-wrap:anywhere;word-break:normal;color:#253346;background:#FFFFFF}
.tv-questions-table tbody tr+tr td{border-top:1px solid #E8E3EC}
.tv-questions-table .tv-question-number{font-weight:700;color:#75449B;margin-right:5px}
.tv-questions-table .tv-response{display:inline-block;border-radius:6px;padding:4px 9px;font-weight:650;font-size:13px;white-space:normal}
.tv-questions-table .tv-response.advance{background:#E8F7EE;color:#145A40}.tv-questions-table .tv-response.improvement{background:#FFF4DF;color:#854D0E}
.tv-questions-table .tv-response.verify{background:#EAF2FF;color:#1E40AF}.tv-questions-table .tv-response.neutral{background:#F1F3F6;color:#64748B}
.tv-questions-table .tv-comment-copy{border-left:3px solid #C6B0D9;padding-left:10px;line-height:1.55}
.tv-questions-table .tv-comment-copy[data-status="si"]{border-color:#16815A}.tv-questions-table .tv-comment-copy[data-status="no"]{border-color:#D97706}
.tv-questions-table .tv-question-meta{font-size:12px;color:#62586D;line-height:1.5;margin-top:8px}
@media(max-width:760px){.tv-questions-table colgroup,.tv-questions-table thead{display:none}.tv-questions-table,.tv-questions-table tbody,.tv-questions-table tr,.tv-questions-table td{display:block;width:100%;box-sizing:border-box}.tv-questions-table tr{padding:10px 14px}.tv-questions-table tbody tr+tr{border-top:1px solid #E8E3EC}.tv-questions-table td{padding:5px 0;border:0!important}.tv-questions-table td:before{content:attr(data-label);display:block;font-size:12px;font-weight:650;color:#62586D;margin-bottom:4px}}
'''


def objective_label(value: str) -> str:
    match=re.match(r'^(O\d{2}(?:/O\d{2})*),\s*(.+)$',value)
    if not match:return value
    title=match[2]
    return title[0].upper()+title[1:]+' ('+match[1]+')'


def questions_table_html(practices: list[dict[str,Any]], dimension: dict[str,Any]) -> str:
    esc=lambda value:html.escape(text_value(value))
    rows=[]
    for position,practice in enumerate(practices,1):
        view=question_analysis(practice,dimension)
        color='advance' if practice['status']=='si' else ('improvement' if practice['status']=='no' else ('neutral' if practice['status']=='no_aplica' else 'verify'))
        answer=quote_survey(view['response_label']) if practice['status'] in {'si','no'} and not practice.get('derived') else view['response_label']
        weps=str(practice['wep'])+(' (relación con '+practice['secondary']+')' if practice['secondary'] else '')
        weight=f"{practice['weight']:g} puntos"
        rows.append('<tr data-question="'+esc(practice['name'])+'">'
            '<td data-label="Pregunta"><span class="tv-question-number">'+esc(practice['source_item'])+'.</span> '+esc(quote_survey(practice['question']))+'</td>'
            '<td data-label="Respuesta"><span class="tv-response '+color+'">'+esc(answer)+'</span></td>'
            '<td data-label="Comentario y acción sugerida"><div class="tv-comment-copy" data-status="'+esc(practice['status'])+'">'+esc(view['comment'])+'</div></td>'
            '<td data-label="Relación con el plan">'+esc(objective_label(practice['objective']))+'<div class="tv-question-meta">Módulo Bitácora '+str(practice['dim'])+'<br>Puntos de referencia: '+esc(weight)+'</div></td></tr>')
    return '<div class="tv-questions-wrap"><table class="tv-questions-table"><colgroup><col style="width:34%"><col style="width:9%"><col style="width:40%"><col style="width:17%"></colgroup><thead><tr><th>Pregunta</th><th>Respuesta</th><th>Comentario y acción sugerida</th><th>Relación con el plan</th></tr></thead><tbody>'+''.join(rows)+'</tbody></table></div>'


def html_report(name: str, result: dict[str,Any], record: Mapping[str,Any]) -> bytes:
    esc=lambda x:html.escape(text_value(x))
    blocks=[]
    for d in result['dimensions']:
        questions=[p for p in result['practices'] if p['dim']==d['id']]
        chart=score_svg(d['score'],'Avance en esta dimensión') if d['applicable'] else '<p>Esta dimensión no corresponde a la actividad indicada en la encuesta.</p>'
        observations=''.join('<p class="advance">'+esc(p['finding'])+'</p>' for p in questions if p['applies'] is True and p['response']=='si')
        observations+=''.join('<p class="improvement"><strong>Acción sugerida:</strong> '+esc(p['next_action'])+'</p>' for p in questions if p['applies'] is True and p['response']=='no')
        observations+=''.join('<p class="verify"><strong>Por confirmar:</strong> '+esc(item)+'</p>' for item in d['verify'])
        blocks.append(f"<h2>{d['id']}. {esc(d['title'])}</h2><p>Puntos: {d['yes_weight']} de {d['app_weight']} puntos posibles. Avance: {percent(d['score'])}. Información completada: {percent(d['coverage'])}.</p>{chart}{observations}<h3>Preguntas, respuestas y comentarios</h3>{questions_table_html(questions,d)}")
    links=''.join(f'<p><a href="{esc(r[1])}">{esc(r[0])}</a></p>' for r in SCREENING_SPEC['resources'])
    for d in DIMENSIONS:
        module_url=get_secret(f"BITACORA_MODULO_{d['id']}_URL")
        if urlsplit(module_url).scheme=='https' and urlsplit(module_url).hostname: links+=f'<p><a href="{esc(module_url)}">Módulo {d["id"]}. {esc(d["title"])}</a></p>'
    presentation=plan_presentation(result)
    plan_block='<h2>Situación del Plan de Igualdad</h2><p>'+esc(presentation['intro'])+'</p><p class="verify">'+esc(presentation['summary'])+'</p>'
    for aspect in presentation['aspects']:
        status=('En la encuesta se marcó '+quote_survey(SCREENING_SPEC['plan_options'][aspect['code']])+'.') if aspect['selected'] else 'No se marcó esta opción. Conviene confirmar si ya se cumple o si todavía está pendiente.'
        next_action='<p><strong>Acción sugerida:</strong> '+esc(aspect['next_action'])+'</p>' if aspect['next_action'] else ''
        plan_block+='<article class="tv-question"><h3>'+esc(aspect['title'])+'</h3><p>'+esc(aspect['meaning'])+'</p><p class="'+('advance' if aspect['selected'] else 'verify')+'">'+esc(status)+'</p>'+next_action+'</article>'
    detail=text_value(RecordFields(record).get('tv_comunicacion_igualdad_detalle')).strip() if normalize_response(RecordFields(record).get('weps_30'))=='si' else ''
    if detail:plan_block+='<h2>Documentos mencionados en la encuesta</h2><p>'+esc(quote_survey(detail))+'</p>'
    fields=RecordFields(record)
    care_detail=text_value(fields.get('tv_cuidados_visitantes_detalle')).strip()
    if normalize_response(fields.get('tv_cuidados_visitantes'))=='si' and care_detail:
        plan_block+='<h2>Apoyos de cuidado para visitantes</h2><p>'+esc(care_detail)+'</p>'
    if text_value(fields.get('tv_evidencia_documental')).strip():
        plan_block+='<p>Se adjuntó un documento de respaldo; no modifica la puntuación. El documento no se reproduce en este informe.</p>'
    overview=score_svg(result['score'],'Resultado general')
    profile=radar_svg(result['dimensions'])+score_matrix_html([profile_row(name,summarize([{'result':result}]))],label_title='Empresa',title='Resultados de las seis dimensiones')
    reading=diagnostic_reading(result)
    for d in result['dimensions']:
        value=d['score']
        bars=(f'<div class="tv-track"><div style="width:{value:g}%"></div></div>' if value is not None else '<div class="tv-track unavailable"></div>')
        overview+=f'<div class="tv-score-row"><span>D{d["id"]}. {esc(d["title"])}</span>{bars}<strong>{esc(percent(value))}</strong></div>'
    content=f'''<!doctype html><html lang="es"><meta charset="utf-8"><title>Diagnóstico Turismo Violeta</title>
<style>body{{font:15px Georgia,serif;color:#253346;max-width:1100px;margin:35px auto;padding:0 20px}}h1,h2{{color:#542778}}table{{border-collapse:collapse;width:100%;margin:20px 0}}th,td{{border:1px solid #ddd;padding:9px;vertical-align:top;text-align:left}}th{{background:#f2eaf7}}.advance{{background:#E8F7EE;color:#145A40}}.improvement{{background:#FFF4DF;color:#854D0E}}.verify{{background:#EAF2FF;color:#1E40AF}}p.advance,p.improvement,p.verify{{padding:13px 16px;border-radius:8px}}p.improvement{{border-left:4px solid #D97706}}.neutral{{color:#64748B}}.tv-donut{{margin:12px 0;text-align:center;width:220px}}.tv-donut figcaption{{font-weight:bold}}.tv-score-row{{display:grid;grid-template-columns:minmax(240px,1.5fr) 1fr 115px;gap:16px;align-items:center;margin:16px 0}}.tv-track{{height:14px;border-radius:7px;background:#F1F3F6;overflow:hidden}}.tv-track div{{height:100%;background:#75449B}}.tv-track.unavailable{{background:#D8DDE5}}.tv-reading{{background:#FAF7FD;border-left:5px solid #75449B;padding:18px 22px;border-radius:10px;line-height:1.65;margin:20px 0}}.tv-question{{border:1px solid #E8DDF1;padding:16px 20px;margin:18px 0;border-radius:10px;break-inside:avoid}}.tv-question h3{{font-size:16px;line-height:1.55}}.tv-question-comment{{background:#FAFAFC;color:#253346;border-left:3px solid #C6B0D9;padding:14px 18px;margin:16px 0;line-height:1.6}}.tv-question-comment p{{margin:8px 0 0}}@media print{{body{{print-color-adjust:exact;-webkit-print-color-adjust:exact}}table{{font-size:10px}}h2{{break-after:avoid}}tr{{break-inside:avoid}}details table{{display:table}}}}@media(max-width:650px){{.tv-score-row{{grid-template-columns:1fr;gap:5px}}}}</style>
<style>{QUESTIONS_TABLE_CSS}{PROFILE_CSS}</style>
<h1>Turismo Violeta: diagnóstico inicial</h1><h2>{esc(name)}</h2><p>Fecha: {esc(date_display(record))}. Modelo: {MODEL_VERSION}.</p>
<p>Avance inicial: <b>{percent(result['score'])}</b> ({result['points']} de {result['applicable_points']} puntos posibles). Información completada: <b>{percent(result['coverage'])}</b>.</p>
<div class="tv-reading"><h2>Lectura del diagnóstico</h2><p>{esc(reading['summary'])}</p><p><strong>{esc(reading['title'])}</strong></p><p>{esc(reading['action'])}</p><p>{esc(reading['information'])}</p></div>
<p>Los gráficos de avance usan tonos lila y violeta, sin niveles de incorporación. En las respuestas: verde = sí; ámbar = no; azul = por confirmar.</p>
<h2>Resultados del diagnóstico</h2>{overview}<p>Los resultados dividen los puntos obtenidos entre los puntos posibles. Las preguntas de cero puntos son descriptivas.</p>
<h2>Perfil de las seis dimensiones</h2>{profile}<p>Cada dimensión se lee en una escala de 0 a 100. El resultado general divide la suma de puntos obtenidos entre la suma de puntos posibles; no promedia los porcentajes de las dimensiones. Una dimensión sin dato queda en gris y sin punto en el gráfico.</p>
{plan_block}{''.join(blocks)}
<h2>Herramientas</h2>{links}<p><a href="{DASHBOARD_URL}">Consultar el dashboard</a></p></html>'''
    return content.encode('utf-8')


def flatten_record(record: Mapping[str,Any], prefix: str='') -> dict[str,Any]:
    out={}
    for k,v in record.items():
        key=prefix+str(k)
        if isinstance(v,dict): out.update(flatten_record(v,key+'/'))
        elif isinstance(v,(list,tuple)):
            if all(isinstance(item,(str,int,float,bool)) for item in v):out[key]=' '.join(map(str,v))
        else: out[key]=v
    return out


def parse_json_page(payload: Any) -> tuple[list[dict[str,Any]],str|None]:
    if isinstance(payload,list): values=payload;next_url=None
    elif isinstance(payload,dict) and isinstance(payload.get('results'),list):values=payload['results'];next_url=payload.get('next')
    else: raise ValueError('La respuesta JSON de Kobo no contiene una lista de registros.')
    return [flatten_record(r) for r in values if isinstance(r,dict)],text_value(next_url).strip() or None


def fetch_kobo_bytes(url: str, token: str, max_bytes: int=100_000_000) -> tuple[bytes,str]:
    """HTTPS only; signed-download redirects never receive the Kobo token."""
    parsed=urlsplit(url)
    if parsed.scheme!='https' or not parsed.hostname or parsed.username or parsed.password:
        raise ValueError('La fuente de Kobo debe ser una URL HTTPS válida.')
    clean_token=re.sub(r'^(?:Token|Bearer)\s+','',text_value(token).strip(),flags=re.I)
    headers={'Accept':'application/json, application/vnd.openxmlformats-officedocument.spreadsheetml.sheet, text/csv', 'Cache-Control':'no-cache'}
    if clean_token: headers['Authorization']='Token '+clean_token
    # Synchronous exports may redirect to a signed storage download. Continue
    # reading that file while stripping credentials before any origin change.
    from urllib.request import HTTPRedirectHandler, build_opener
    class SameOriginRedirect(HTTPRedirectHandler):
        def redirect_request(self,req,fp,code,msg,hdrs,newurl):
            new=urlsplit(newurl)
            if new.scheme!='https' or new.username or new.password:
                raise ValueError('La fuente redirige a una URL no válida.')
            forwarded=super().redirect_request(req,fp,code,msg,hdrs,newurl)
            if forwarded is not None and (new.hostname,new.port)!=(parsed.hostname,parsed.port):
                forwarded.remove_header('Authorization');forwarded.remove_header('Cookie')
            return forwarded
    opener=build_opener(SameOriginRedirect())
    with opener.open(Request(url,headers=headers),timeout=60) as response:
        data=response.read(max_bytes+1)
        if len(data)>max_bytes: raise ValueError('La fuente supera el tamaño máximo de lectura configurado.')
        return data,text_value(response.headers.get('Content-Type','')).lower()


def load_source_uncached(url: str, token: str) -> tuple[Any,dict[str,Any]]:
    """Read XML-header exports or paginated API JSON without dropping new fields."""
    import pandas as pd
    data,kind=fetch_kobo_bytes(url,token)
    if 'json' in kind or data.lstrip().startswith((b'{',b'[')):
        rows,nxt=parse_json_page(json.loads(data));seen={url};pages=1
        while nxt:
            nxt=urljoin(url,nxt)
            if urlsplit(nxt)[:2]!=urlsplit(url)[:2]: raise ValueError('Kobo devolvió una página en otro servidor.')
            if nxt in seen or pages>=500: raise ValueError('La paginación de Kobo está incompleta o es circular.')
            seen.add(nxt);pages+=1;more,_=fetch_kobo_bytes(nxt,token);page,nxt=parse_json_page(json.loads(more));rows.extend(page)
        frame=pd.DataFrame(rows)
        if frame.columns.duplicated().any():raise ValueError('Hay encabezados duplicados en la fuente.')
        return frame,{}
    if data[:2]==b'PK':
        sheets=pd.read_excel(io.BytesIO(data),sheet_name=None,dtype=str,keep_default_na=False)
        if 'survey' in sheets and 'type' in sheets['survey'].columns:
            raise ValueError('La fuente es un XLSForm. Se necesita la exportación de respuestas, no la definición del formulario.')
        cleaned={str(k):v.rename(columns=clean_col).dropna(how='all') for k,v in sheets.items()}
        if not cleaned:return pd.DataFrame(),{}
        name=next(iter(cleaned));frame=cleaned.pop(name)
    else:
        try: frame=pd.read_csv(io.BytesIO(data),dtype=str,keep_default_na=False,sep=None,engine='python',encoding='utf-8-sig')
        except (UnicodeDecodeError,ValueError) as exc: raise ValueError('La fuente no corresponde a una exportación CSV/XLSX ni JSON de Kobo.') from exc
        frame=frame.rename(columns=clean_col);cleaned={}
    if frame.columns.duplicated().any(): raise ValueError('Hay encabezados duplicados en la exportación.')
    # Drop fully blank rows without turning legitimate No or zero values into nulls.
    frame=frame.loc[frame.apply(lambda r:any(text_value(v).strip() for v in r),axis=1)].reset_index(drop=True)
    return frame,cleaned


def get_secret(name: str, default: str='') -> str:
    try: return text_value(st.secrets.get(name,default)).strip()
    except Exception: return default


def find_field_column(df: Any, field_name: str) -> str|None:
    if field_name in df.columns:return field_name
    candidates=[c for c in df.columns if canonical_field(c)==canonical_field(field_name)]
    return candidates[0] if len(candidates)==1 else None


def records_from_frame(df: Any) -> list[dict[str,Any]]:
    return [{str(k):v for k,v in row.items()} for row in df.to_dict(orient='records')]


def province_label(record: Mapping[str,Any]) -> str:
    f=RecordFields(record);raw=f.get(get_secret('PROVINCE_COLUMN') or 'provincia_operacion',aliases=['Provincia de operación','15.1 Provincia'])
    value=norm_text(raw)
    if value in SCREENING_SPEC['province_codes']:return SCREENING_SPEC['province_codes'][value]
    for name in SCREENING_SPEC['provinces']:
        if value==norm_text(name):return name
    return 'Sin provincia'


def public_provinces(entries: list[dict[str,Any]]) -> list[dict[str,Any]]:
    counts=Counter(province_label(e['record']) for e in entries)
    return [{'Provincia':name,'Empresas':n,'lat':SCREENING_SPEC['provinces'][name][0],'lon':SCREENING_SPEC['provinces'][name][1]}
            for name,n in counts.items() if name in SCREENING_SPEC['provinces']]


def render_header() -> None:
    st.title('Dashboard empresarial | Turismo Violeta')
    st.caption("Versión activa: " + APP_VERSION)
    st.write('Una primera mirada a cómo está la empresa en igualdad de género y por dónde puede empezar a mejorar. Los resultados se organizan en seis dimensiones.')


def public_css() -> None:
    st.markdown('''<style>
    .block-container {padding-top:2rem;max-width:1550px}
    .tv-card {background:#fff;border:1px solid #e9e3ef;border-radius:14px;padding:18px 22px;margin:12px 0}
    .tv-kpi {background:#faf7fd;border:1px solid #e9e3ef;border-radius:12px;padding:16px;min-height:112px}
    .tv-kpi-label {font-size:.85rem;color:#62586d}.tv-kpi-value {font-size:1.8rem;color:#542778;font-weight:750}
    div[role="radiogroup"] {gap:.25rem;border-bottom:1px solid #e7e7ec;padding-bottom:.3rem;margin-bottom:1rem}
    div[role="radiogroup"] label {padding:.4rem .7rem;border-radius:8px 8px 0 0}
    .tv-reading {background:#FAF7FD;border:1px solid #E8DDF1;border-left:5px solid #75449B;border-radius:12px;padding:20px 24px;margin:18px 0 24px}
    .tv-reading h3 {font-size:1.15rem;margin:0 0 12px;color:#542778}
    .tv-reading p {margin:10px 0;line-height:1.65;color:#253346}
    .tv-reading .tv-information {font-size:.9rem;color:#62586D}
    .tv-question-comment {background:#FAFAFC;color:#253346;border-left:3px solid #C6B0D9;padding:14px 18px;margin:14px 0 16px;border-radius:0 8px 8px 0;line-height:1.6}
    .tv-question-comment p {margin:8px 0 0}
    .tv-answer {font-weight:650;padding:6px 12px;border-radius:6px;display:inline-block;margin-top:8px}
    .tv-answer.advance {background:#E8F7EE;color:#145A40}.tv-answer.improvement {background:#FFF4DF;color:#854D0E}
    .tv-answer.verify {background:#EAF2FF;color:#1E40AF}.tv-answer.neutral {background:#F1F3F6;color:#64748B}
    </style>''',unsafe_allow_html=True)
    st.markdown('<style>'+QUESTIONS_TABLE_CSS+PROFILE_CSS+'</style>',unsafe_allow_html=True)


def metric_cards(cards: list[tuple[str,Any]]) -> None:
    for col,(label,value) in zip(st.columns(len(cards)),cards):
        with col:
            st.markdown(f'<div class="tv-kpi"><div class="tv-kpi-label">{html.escape(label)}</div><div class="tv-kpi-value">{html.escape(str(value))}</div></div>',unsafe_allow_html=True)


def score_figure(score: float|None, title: str, height: int=250) -> Any:
    known=score is not None and math.isfinite(score)
    fig=go.Figure(go.Pie(
        values=[score,100-score] if known else [1],
        labels=['Avances según las respuestas','Por mejorar'] if known else ['Sin información'],
        hole=.78,sort=False,direction='clockwise',rotation=0,
        marker=dict(colors=['#75449B','#EEE5F5'] if known else [STATUS_COLORS['empty']],line=dict(color='white',width=2)),
        textinfo='none',hovertemplate='%{label}: %{value:.0f} %<extra></extra>' if known else None,
        hoverinfo=None if known else 'skip'))
    fig.add_annotation(text=percent(score) if known else 'Sin información',x=.5,y=.5,showarrow=False,font=dict(size=25 if known else 16,color='#253346'))
    fig.update_layout(title=dict(text=title,x=.5,xanchor='center',font=dict(size=15)),height=height,
                      margin=dict(l=15,r=15,t=45,b=15),showlegend=False,paper_bgcolor='rgba(0,0,0,0)')
    return fig


def practice_counts_figure(dimensions: list[dict[str,Any]]) -> Any:
    labels=[f"D{d['id']}" for d in dimensions]
    fig=go.Figure()
    for field,label,color in [('yes','En marcha',STATUS_COLORS['yes']),('no','Por mejorar',STATUS_COLORS['no']),('unknown','Por confirmar',STATUS_COLORS['unknown'])]:
        fig.add_trace(go.Bar(x=[d[field] for d in dimensions],y=labels,name=label,orientation='h',marker_color=color,
                            text=[str(d[field]) if d[field] else '' for d in dimensions],textposition='inside',
                            customdata=[d['title'] for d in dimensions],hovertemplate='%{customdata}<br>'+label+': %{x}<extra></extra>'))
    fig.update_layout(title='Respuestas por dimensión',barmode='stack',height=330,margin=dict(l=15,r=20,t=50,b=60),
                      xaxis=dict(title='Número de medidas evaluadas',dtick=1,fixedrange=True),
                      yaxis=dict(autorange='reversed',fixedrange=True),
                      legend=dict(orientation='h',yanchor='top',y=-.2,x=0),paper_bgcolor='rgba(0,0,0,0)')
    return fig


def render_questions(practices: list[dict[str,Any]], dimension: dict[str,Any]) -> None:
    st.markdown(questions_table_html(practices,dimension),unsafe_allow_html=True)


def dimension_figure(dimensions: list[dict[str,Any]], title: str='') -> Any:
    values=[d['score'] for d in dimensions]
    fig=go.Figure(go.Bar(x=values,y=[f"D{d['id']}. {d['title']}" for d in dimensions],orientation='h',
                        marker_color='#75449B',text=[percent(x) for x in values],textposition='outside',cliponaxis=False))
    fig.update_layout(title=title,height=410,margin=dict(l=10,r=100,t=30,b=30),
                      xaxis=dict(range=[0,105],title='Avance inicial (%)',fixedrange=True),
                      yaxis=dict(autorange='reversed',fixedrange=True,automargin=True),showlegend=False)
    return fig


def radar_figure(dimensions: list[dict[str,Any]], title: str='Perfil de las seis dimensiones') -> Any:
    values=[d['score'] for d in dimensions]
    complete=all(value is not None for value in values)
    labels=[f'D{d["id"]}. '+'<br>'.join(DIMENSION_SHORT_LABELS[d['id']]) for d in dimensions]
    details=[[html.escape(d['title']),percent(d['score']),percent(d['coverage'])] for d in dimensions]
    fig=go.Figure(go.Scatterpolar(r=values+values[:1],theta=[i*60 for i in range(len(dimensions)+1)],
        customdata=details+details[:1],mode='lines+markers',connectgaps=False,
        fill='toself' if complete else 'none',fillcolor='rgba(117,68,155,0.14)',
        line=dict(color='#75449B',width=3),marker=dict(color='#75449B',size=8),
        hovertemplate='%{customdata[0]}<br>Avance: %{customdata[1]}<br>Información completada: %{customdata[2]}<extra></extra>'))
    fig.update_layout(title=dict(text=html.escape(title),x=.5,xanchor='center',font=dict(size=17)),
        height=520,margin=dict(l=105,r=105,t=90,b=70),showlegend=False,
        paper_bgcolor='rgba(0,0,0,0)',font=dict(color='#253346',size=12),
        polar=dict(bgcolor='rgba(0,0,0,0)',radialaxis=dict(range=[0,100],tickvals=[0,20,40,60,80,100],
                    ticksuffix=' %',angle=90,gridcolor='#D8DDE5',linecolor='#D8DDE5',tickfont=dict(size=10)),
                   angularaxis=dict(rotation=90,direction='clockwise',tickmode='array',tickvals=[i*60 for i in range(6)],
                    ticktext=labels,gridcolor='#D8DDE5',linecolor='#D8DDE5')))
    if not any(value is not None for value in values):
        fig.add_annotation(text='Sin información',x=.5,y=.5,showarrow=False,bgcolor='white')
    return fig


def render_province_profile(entries: list[dict[str,Any]], key: str) -> None:
    rows=province_profiles(entries)
    if not rows:return
    st.subheader('Perfil por provincia y dimensión')
    options=['Todas las empresas']+[row['label'] for row in rows if not row['total']]
    selected=st.selectbox('Provincia que se muestra en el gráfico',options,key=key+'_profile_province')
    row=rows[-1] if selected==options[0] else next(r for r in rows[:-1] if r['label']==selected)
    st.plotly_chart(radar_figure(row['dimensions'],selected+': perfil de dimensiones'),width='stretch',config=CHART_CONFIG,key=key+'_radar')
    st.caption('La escala va de 0 a 100. Cuanto más lejos del centro, mayor es el avance. Una dimensión sin resultado queda sin punto; un resultado de 0 % sí se muestra en el centro.')
    st.markdown(score_matrix_html(rows),unsafe_allow_html=True)
    st.caption('Cada celda es el promedio de las empresas con resultado en ese tema. El promedio general se calcula sobre las empresas, por lo que cada provincia puede tener un número distinto de participantes. La última columna promedia el resultado ponderado de cada empresa. El índice individual se calcula por puntos posibles. Fuente: encuestas de Turismo Violeta, V21.')
    st.download_button('Descargar tabla por provincia (CSV)',csv_bytes(profile_csv_rows(rows)),file_name='resultados_provincia_dimension_V21.csv',mime='text/csv',key=key+'_province_download')


def route_figure(routes: dict[str,int]) -> Any:
    keys=[r for r in ROUTE_LABELS if routes.get(r,0)]
    fig=go.Figure(go.Bar(x=[routes[k] for k in keys],y=[ROUTE_LABELS[k] for k in keys],orientation='h',
                        marker_color=[ROUTE_COLORS[k] for k in keys],text=[routes[k] for k in keys],textposition='outside'))
    fig.update_layout(height=360,margin=dict(l=10,r=40,t=25,b=25),xaxis=dict(title='Empresas',dtick=1),yaxis=dict(autorange='reversed',automargin=True),showlegend=False)
    return fig


def render_resources(key: str) -> None:
    with st.expander('Herramientas de la Bitácora y acciones sugeridas'):
        for label,url,download in SCREENING_SPEC['resources']:
            st.markdown(f'[{label}]({url}) · [Descargar]({download})')
        for d in DIMENSIONS:
            module_url=get_secret(f"BITACORA_MODULO_{d['id']}_URL")
            if urlsplit(module_url).scheme=='https' and urlsplit(module_url).hostname:
                st.link_button(f"Módulo {d['id']}. {d['title']}",module_url)
        form_url=get_secret('KOBO_FORM_URL')
        if form_url and urlsplit(form_url).scheme=='https':
            st.link_button('Abrir formulario para responder o cargar documentación',form_url)


def plan_stage_rows(result: dict[str,Any]) -> list[dict[str,Any]]:
    plan=result['plan']
    if not plan['active']:return []
    return [{'Etapa':SCREENING_SPEC['plan_options'][code],
             'Estado':'Indicado en la encuesta' if code in plan['confirmed'] else 'Por confirmar o completar',
             'Acción sugerida':'' if code in plan['confirmed'] else action.strip()} for code,_,action in PLAN_STAGES]


def render_plan(record: Mapping[str,Any], result: dict[str,Any]) -> None:
    presentation=plan_presentation(result)
    st.subheader('Situación del Plan de Igualdad')
    st.write(presentation['intro'])
    st.info(presentation['summary'])
    aspects=presentation['aspects']
    for offset in range(0,len(aspects),2):
        for column,aspect in zip(st.columns(2),aspects[offset:offset+2]):
            with column:
                with st.container(border=True):
                    st.markdown('**'+aspect['title']+'**')
                    st.write(aspect['meaning'])
                    if aspect['selected']:
                        st.success('En la encuesta se marcó '+quote_survey(SCREENING_SPEC['plan_options'][aspect['code']])+'.')
                    else:
                        st.info('No se marcó esta opción. Conviene confirmar si ya se cumple o si todavía está pendiente.')
                        st.write('**Acción sugerida:** '+aspect['next_action'])
    st.caption('Las etapas del plan son descriptivas y no suman puntos adicionales. La existencia del plan aporta 3 puntos.')
    f=RecordFields(record)
    if normalize_response(f.get('weps_30'))=='si':
        detail=text_value(f.get('tv_comunicacion_igualdad_detalle')).strip()
        if detail:
            st.markdown('**Documentos mencionados en la encuesta**')
            st.write(quote_survey(detail))
    care_detail=text_value(f.get('tv_cuidados_visitantes_detalle')).strip()
    if normalize_response(f.get('tv_cuidados_visitantes'))=='si' and care_detail:
        st.markdown('**Apoyos de cuidado para visitantes**')
        st.text(care_detail)
    evidence=text_value(f.get('tv_evidencia_documental_URL')).strip()
    if text_value(f.get('tv_evidencia_documental')).strip():
        st.caption('Se adjuntó un documento de respaldo. Su revisión no altera la puntuación.')
    if evidence:
        parsed=urlsplit(evidence)
        if parsed.scheme=='https' and parsed.hostname and not parsed.username and not parsed.password:
            st.link_button('Consultar respaldo adjunto en Kobo',evidence)


def render_result(entry: dict[str,Any], key: str='company') -> None:
    result=entry['result'];record=entry['record'];name=entry['company']
    st.divider();st.subheader(name or 'Resultado de la empresa')
    st.caption('Fecha del registro: '+date_display(record))
    if not result['evaluable']:
        st.info('No se puede mostrar el diagnóstico de este registro con el modelo V21. Esto no significa necesariamente que la encuesta esté incompleta.')
        st.caption('Versión activa del dashboard: '+APP_VERSION)
        marker=text_value(RecordFields(record).get('sc_version_modelo')).strip()
        st.caption('Modelo esperado: '+MODEL_VERSION)
        # Model markers are fixed metadata, not credentials or free-text responses.
        if re.fullmatch(r'TV_SCREENING_[A-Za-z0-9_]{1,80}',marker):
            st.caption('Modelo del registro: '+marker)
        else:
            st.caption('Modelo del registro: no identificado en la exportación.')
        if result['classification'] not in {'v21','v21_sin_marca'}:
            st.caption('Revisar que la exportación TURISMO incluya el campo sc_version_modelo y las respuestas de V21; los registros anteriores se mantienen separados.')
        for issue in result['issues']:st.caption(issue)
        return
    metric_cards([('Avance inicial',percent(result['score'])),('Puntos obtenidos / posibles',f"{result['points']} / {result['applicable_points']}"),('Información completada',percent(result['coverage'])),('Medidas por poner en marcha',result['totals']['no']),('Respuestas por confirmar',result['totals']['por_verificar'])])
    reading=diagnostic_reading(result)
    esc=lambda value:html.escape(text_value(value))
    st.markdown('<div class="tv-reading"><h3>Lectura del diagnóstico</h3><p>'+esc(reading['summary'])+'</p><p><strong>'+esc(reading['title'])+'</strong></p><p>'+esc(reading['action'])+'</p><p class="tv-information">'+esc(reading['information'])+'</p></div>',unsafe_allow_html=True)
    if result['provisional']:st.info('Todavía hay información que necesita revisarse para completar el diagnóstico.')
    if result['critical_pending']:st.warning(f"Hay {result['critical_pending']} medidas básicas de protección por verificar.")
    if result['differences']:st.warning('Hay diferencias de cálculo con Kobo. La administración puede revisar el detalle.')
    if result['text_differences']:st.caption('Los textos se han actualizado. Las diferencias de redacción con formularios anteriores no modifican los puntos.')
    st.caption('Los gráficos de avance usan tonos lila y violeta, sin niveles de incorporación. En las respuestas: verde = sí; ámbar = no; azul = por confirmar.')
    general,comparison=st.columns([1,2])
    with general:
        st.plotly_chart(score_figure(result['score'],'Resultado general',height=330),width='stretch',config=CHART_CONFIG,key=key+'_general_donut')
    with comparison:
        st.plotly_chart(dimension_figure(result['dimensions']),width='stretch',config=CHART_CONFIG,key=key+'_dims')
    st.subheader('Perfil de las seis dimensiones')
    st.plotly_chart(radar_figure(result['dimensions']),width='stretch',config=CHART_CONFIG,key=key+'_radar')
    st.markdown(score_matrix_html([profile_row(name,summarize([entry]))],label_title='Empresa',title='Resultados de las seis dimensiones'),unsafe_allow_html=True)
    st.caption('La escala va de 0 a 100. Cuanto más lejos del centro, mayor es el avance. El resultado general divide la suma de puntos obtenidos entre la suma de puntos posibles; no promedia los porcentajes de las dimensiones. Sin dato indica una dimensión sin respuestas evaluables o que no corresponde a la actividad. Fuente: encuesta de Turismo Violeta, V21.')
    st.plotly_chart(practice_counts_figure(result['dimensions']),width='stretch',config=CHART_CONFIG,key=key+'_response_counts')
    baseline=entry.get('baseline')
    if baseline:
        st.subheader('Avances respecto de la línea base')
        st.write(f"Línea base comparable ({baseline['date']}): {percent(baseline['score'])}. Resultado actual: {percent(result['score'])}. Cambio: {result['score']-baseline['score']:+.1f} puntos porcentuales.")
        st.dataframe(display_percent_columns([{'Dimensión':d['title'],'Línea base (%)':baseline['dimensions'][i]['score'],'Actual (%)':d['score']} for i,d in enumerate(result['dimensions'])]),hide_index=True,width='stretch')
    else: st.caption('Sin línea base V21 anterior comparable (mismas preguntas que suman puntos y respuestas completas).')
    render_plan(record,result)
    for d in result['dimensions']:
        with st.expander(f"{d['id']}. {d['title']}",expanded=True):
            questions=[p for p in result['practices'] if p['dim']==d['id']]
            if d['applicable']==0:
                st.info('Según la actividad indicada en la encuesta, esta dimensión no corresponde a la empresa.');continue
            st.caption(f"Puntos obtenidos: {d['yes_weight']} de {d['app_weight']} puntos posibles (máximo de referencia: {d['weight']}). Avance: {percent(d['score'])}. Información completada: {percent(d['coverage'])}.")
            chart,counts=st.columns([1,2])
            with chart:
                st.plotly_chart(score_figure(d['score'],'Avance en esta dimensión',height=210),width='stretch',config=CHART_CONFIG,key=f"{key}_donut_d{d['id']:02d}")
            with counts:
                st.markdown('**Respuestas de esta dimensión**')
                metric_cards([('En marcha',d['yes']),('Por mejorar',d['no']),('Por confirmar',d['unknown'])])
            left,right=st.columns(2)
            with left:
                st.markdown('**Lo que ya está en marcha**')
                if d['advances']:
                    for p in questions:
                        if p['applies'] is True and p['response']=='si':st.success(p['finding'])
                else:st.write('Por ahora, las respuestas no muestran medidas en marcha en esta dimensión.')
            with right:
                st.markdown('**Acciones sugeridas**')
                if d['actions']:
                    for p in questions:
                        if p['applies'] is True and p['response']=='no':st.warning(p['next_action'])
                elif not d['unknown']:st.write('Mantener las medidas que ya se realizan y revisar los avances periódicamente.')
                if d['verify']:
                    st.markdown('**Por confirmar**')
                    for item in d['verify']:st.info(item)
            st.markdown('**Preguntas, respuestas y comentarios**')
            render_questions(questions,d)
    f=RecordFields(record);commitments=multiple_selection(f,'compromisos_iniciales',SCREENING_SPEC['commitment_options'])['selected']
    if commitments:
        labels=[d['title'] for d in result['dimensions'] if f"d{d['id']:02d}" in commitments]
        st.write('**Categorías elegidas para las primeras acciones:** '+('; '.join(labels) if labels else 'Revisar selección en el formulario.'))
        deadline=text_value(f.get('plazo_inicial'))
        if deadline in {'30','60','90'}:st.write('**Plazo de revisión:** '+deadline+' días.')
    a,b=st.columns(2)
    slug=re.sub('[^a-z0-9]+','_',norm_text(name)).strip('_')[:70] or 'empresa'
    a.download_button('Descargar diagnóstico y acciones (HTML)',data=html_report(name,result,record),file_name=f'diagnostico_{slug}_V21.html',mime='text/html',key=key+'_html',on_click='ignore')
    b.download_button('Descargar matriz de acciones (CSV)',data=csv_bytes(plan_rows(result)),file_name=f'acciones_{slug}_V21.csv',mime='text/csv',key=key+'_csv',on_click='ignore')
    render_resources(key)


def render_company_view(entries: list[dict[str,Any]]) -> None:
    st.subheader('Acceso a resultados de empresa')
    available=[e for e in entries if e['company'] and normalize_response(RecordFields(e['record']).get('consentimiento'))=='si']
    if not available:
        st.info('Aún no hay registros con consentimiento disponibles para la consulta.');return
    available=sorted(available,key=lambda e:(norm_text(e['company']),e['key']))
    names=Counter(norm_text(e['company']) for e in available)
    def label(i):
        e=available[i]
        return e['company']+(' (RUC termina en '+e['key'][-4:]+')' if names[norm_text(e['company'])]>1 else '')
    with st.form('company_access'):
        a,b=st.columns([1.2,1])
        choice=a.selectbox('Nombre de empresa',range(len(available)),format_func=label,key='company_selection')
        code=b.text_input('Código de acceso',type='password',key='company_code')
        submitted=st.form_submit_button('Consultar diagnóstico')
    if not submitted:return
    entry=available[choice]
    if not credentials_match(entry['record'],code,get_secret('ACCESS_CODE_COLUMN')):
        st.error('La empresa y el código de acceso no coinciden.');return
    st.success('Código validado. Se muestran los resultados de la empresa seleccionada.')
    render_result(entry,'company_result')


def render_map(entries: list[dict[str,Any]], key: str) -> None:
    data=public_provinces(entries)
    st.subheader('Cobertura territorial')
    st.caption('Empresas por provincia de operación. Los puntos representan referencias provinciales y no ubicaciones exactas de empresas.')
    if not data:st.info('No se dispone de provincias válidas para representar en el mapa.');return
    frame=pd.DataFrame(data).sort_values(['Empresas','Provincia'],ascending=[False,True])
    left,right=st.columns([3,1])
    province=right.selectbox('Enfocar provincia',['Todo Ecuador']+frame['Provincia'].tolist(),key=key+'_province')
    mapped=frame if province=='Todo Ecuador' else frame[frame['Provincia']==province]
    mapped=mapped.copy();mapped['color']='#75449BDD';mapped['size']=mapped['Empresas'].apply(lambda n:min(10000,2400+1000*math.log1p(n)))
    with left:st.map(mapped,latitude='lat',longitude='lon',color='color',size='size',zoom=5 if province=='Todo Ecuador' else 8)
    right.dataframe(frame[['Provincia','Empresas']],hide_index=True,width='stretch')


def aggregate_practices(entries: list[dict[str,Any]]) -> list[dict[str,Any]]:
    valid=[e for e in entries if e['result']['evaluable']]
    rows=[]
    for q in QUESTIONS:
        items=[next(p for p in e['result']['practices'] if p['name']==q['name']) for e in valid]
        items=[p for p in items if p['applies'] is True]
        yes=sum(p['response']=='si' for p in items);no=sum(p['response']=='no' for p in items);unknown=len(items)-yes-no
        rows.append({'Dimensión':q['dim'],'Código metodológico':q['source_item'],'Indicador':q['name'],'Puntos de referencia':q['weight'],'Práctica':q['question'],'Empresas a las que corresponde la pregunta':len(items),
                     'Sí':yes,'No':no,'Por verificar':unknown,'% Sí entre respuestas conocidas':100*yes/(yes+no) if yes+no else None,
                     'Información disponible (%)':100*(yes+no)/len(items) if items else None,
                     'Acciones sugeridas según las respuestas':'; '.join(dict.fromkeys(p['next_action'] for p in items if p['response']=='no')),'WEP principal':q['wep'],'Objetivo del plan':q['objective']})
    return rows


def render_public_summary(entries: list[dict[str,Any]], records_n: int) -> None:
    summary=summarize(entries);valid=summary['evaluable']
    st.subheader('Resumen público')
    metric_cards([('Empresas con diagnóstico V21',summary['companies']),('Avance promedio',percent(summary['score'])),
                  ('Información completada',percent(summary['coverage'])),('Dimensiones',6)])
    st.caption(f"Se toma la respuesta más reciente de cada empresa. En {summary['scores_n']} empresas hay información para calcular un resultado. El promedio resume esos resultados y ayuda a comparar los avances.")
    if not valid:st.info('Aún no hay diagnósticos V21 válidos para resumir. Los registros de otras versiones se revisan por separado en administración.');return
    if not summary['same_parameters']:st.warning('Algunas empresas tienen pesos o criterios de cálculo distintos. Para compararlas, la administración debe elegir un mismo esquema de cálculo.')
    st.caption('Esta primera mirada se basa en lo indicado en las encuestas. El siguiente paso es revisar los avances con los documentos que los respaldan.')
    a,b=st.columns([1.3,1])
    with a:
        st.markdown('**Avances por dimensión**')
        st.plotly_chart(dimension_figure(summary['dimensions']),width='stretch',config=CHART_CONFIG,key='public_dimensions')
    with b:
        st.markdown('**Acción sugerida**')
        st.plotly_chart(route_figure(summary['routes']),width='stretch',config=CHART_CONFIG,key='public_routes')
    render_map(valid,'public_map')
    render_province_profile(valid,'public')
    render_resources('public')


def company_summary_row(e: dict[str,Any]) -> dict[str,Any]:
    r=e['result']
    return {'Empresa':e['company'],'Provincia':province_label(e['record']),'Avance (%)':r['score'],
            'Información completada (%)':r['coverage'],'Siguiente paso':r['route_label'],
            'Medidas de protección pendientes':r['critical_no'],'Medidas en marcha':r['totals']['si'],
            'Medidas pendientes':r['totals']['no'],'Por confirmar':r['totals']['por_verificar'],
            'Aspectos del plan indicados en la encuesta':r['plan']['count'] if r['plan']['active'] else None,
            'Plan de Igualdad vigente':RESPONSE_LABELS[r['plan']['response']], 'Puntos obtenidos':r['points'], 'Puntos posibles':r['applicable_points'],
            'Etapas por verificar':bool(r['plan']['pending']),
            'Diferencias con Kobo':len(r['differences']),'Fecha':date_display(e['record']),
            **{f"D{d['id']} (%)":d['score'] for d in r['dimensions']}}


def display_percent_columns(rows: list[dict[str,Any]]) -> Any:
    """Display integer percentages without changing underlying values or exports."""
    frame=pd.DataFrame(rows)
    for col in frame.columns:
        if '(%)' in str(col) or str(col).startswith('% '):
            frame[col]=frame[col].map(lambda x: None if pd.isna(x) else math.floor(float(x)+0.5))
    return frame


def render_admin_dashboard(entries: list[dict[str,Any]], records: list[dict[str,Any]]) -> None:
    st.subheader('Panel administrativo')
    configured=get_secret('ADMIN_PASSWORD')
    typed=st.text_input('Clave de administrador',type='password',key='admin_password')
    if not configured:
        st.info('El acceso administrativo debe ser habilitado por quien administra la aplicación.');return
    if not admin_password_matches(typed,configured):
        st.info('Ingresar la clave de administrador para continuar.');return
    with st.expander('Exportaciones de Kobo'):
        st.write('Exportación TURISMO, con nombres XML de los campos de V21. Las descargas pueden requerir acceso a Kobo.')
        a,b=st.columns(2)
        a.link_button('Descargar respuestas originales (Excel)',SCREENING_SPEC['export']['data_url_xlsx'])
        b.link_button('Descargar respuestas originales (CSV)',SCREENING_SPEC['export']['data_url_csv'])
    if st.button('Actualizar datos desde Kobo',key='refresh_data'):
        st.cache_data.clear();st.rerun()
    valid=[e for e in entries if e['result']['evaluable']]
    historical=[e for e in entries if not e['result']['evaluable']]
    signatures=sorted({model_signature(e['result']) for e in valid})
    selected_signature=st.selectbox('Esquema de cálculo',['Todos']+signatures,key='admin_model_signature') if len(signatures)>1 else 'Todos'
    if selected_signature!='Todos':valid=[e for e in valid if model_signature(e['result'])==selected_signature]
    a,b,c=st.columns([1.5,1,1.3])
    ids=[e['key'] for e in valid];label={e['key']:e['company'] for e in valid}
    selected=a.multiselect('Empresas',ids,format_func=lambda x:label[x],key='admin_companies')
    provinces=sorted({province_label(e['record']) for e in valid})
    selected_provinces=b.multiselect('Provincia de operación',provinces,key='admin_provinces')
    routes=[k for k in ROUTE_LABELS if k!='no_evaluable']
    selected_routes=c.multiselect('Siguiente paso',routes,default=routes,format_func=lambda x:ROUTE_LABELS[x],key='admin_routes')
    a,b=st.columns([1.5,1])
    limits=a.slider('Rango de avance inicial',0,100,(0,100),key='admin_score_range')
    include_unknown=b.checkbox('Incluir empresas que todavía no tienen resultado',value=True,key='admin_include_unknown')
    filtered=[e for e in valid if (not selected or e['key'] in selected)
              and (not selected_provinces or province_label(e['record']) in selected_provinces)
              and e['result']['route'] in selected_routes
              and ((include_unknown and e['result']['score'] is None) or (e['result']['score'] is not None and limits[0]<=e['result']['score']<=limits[1]))]
    st.caption(f"Los filtros muestran {len(filtered)} empresas con diagnóstico V21. En Datos y calidad se pueden revisar {len(historical)} registros que necesitan atención. En total, la fuente contiene {len(records)} envíos.")
    view=st.radio('Vista administrativa',['Resumen general','Comparación y brechas','Detalle por empresa','Datos y calidad'],horizontal=True,key='admin_view')
    if view=='Datos y calidad':
        quality=[]
        for e in entries:
            r=e['result']
            quality.append({'Empresa':e['company'],'Versión':r['classification'],'Valorable V21':r['evaluable'],
                            'Diferencias con Kobo':len(r['differences']),'Campos contrastados':r['checked_fields'],
                            'Observaciones':'; '.join(r['issues']+r['notices'])})
        st.dataframe(pd.DataFrame(quality),hide_index=True,width='stretch')
        discrepancy=[{'Empresa':e['company'],**diff} for e in entries for diff in e['result']['differences']]
        if discrepancy:st.dataframe(pd.DataFrame(discrepancy),hide_index=True,width='stretch')
        text_discrepancy=[{'Empresa':e['company'],**diff} for e in entries for diff in e['result']['text_differences']]
        if text_discrepancy:
            st.markdown('**Diferencias de redacción (no afectan los puntos)**')
            st.dataframe(pd.DataFrame(text_discrepancy),hide_index=True,width='stretch')
        st.caption('Se vuelve a calcular el resultado a partir de las respuestas y se compara con los cálculos que vienen de Kobo. Solo se comparan los campos incluidos en la descarga.')
        st.download_button('Descargar control de calidad (CSV)',csv_bytes(quality),file_name='calidad_diagnosticos_V21.csv',mime='text/csv',key='admin_quality_download')
        return
    if not filtered:st.info('Los filtros no devuelven diagnósticos V21.');return
    summary=summarize(filtered)
    if view=='Resumen general':
        metric_cards([('Empresas',len(filtered)),('Avance promedio',percent(summary['score'])),('Información completada',percent(summary['coverage'])),('Con diferencias de cálculo',summary['discrepancies'])])
        if not summary['same_parameters']:st.warning('Filtrar un esquema de cálculo para obtener promedios comparables.')
        a,b=st.columns([1.3,1])
        with a:st.plotly_chart(dimension_figure(summary['dimensions']),width='stretch',config=CHART_CONFIG,key='admin_dims')
        with b:st.plotly_chart(route_figure(summary['routes']),width='stretch',config=CHART_CONFIG,key='admin_route_chart')
        render_map(filtered,'admin_map')
        render_province_profile(filtered,'admin')
    elif view=='Comparación y brechas':
        table=[company_summary_row(e) for e in filtered]
        st.dataframe(display_percent_columns(table),hide_index=True,width='stretch')
        if summary['same_parameters']:
            profiles=[profile_row(e['company'],summarize([e])) for e in filtered]+[profile_row('Promedio general',summary,total=True)]
            st.markdown(score_matrix_html(profiles,label_title='Empresa',title='Comparación de avances por empresa'),unsafe_allow_html=True)
            st.caption('La última fila promedia las empresas con resultado. Cada dimensión se lee por separado; la última columna usa el resultado calculado a partir de los puntos obtenidos. El gris indica que falta información.')
        practices=aggregate_practices(filtered)
        st.markdown('**Avances, mejoras y primeros pasos por pregunta**')
        st.dataframe(display_percent_columns(practices),hide_index=True,width='stretch')
        a,b=st.columns(2)
        a.download_button('Descargar comparación (CSV)',csv_bytes(table),file_name='comparacion_empresas_V21.csv',mime='text/csv',key='admin_comparison_download')
        b.download_button('Descargar prácticas y brechas (CSV)',csv_bytes(practices),file_name='practicas_brechas_V21.csv',mime='text/csv',key='admin_practices_download')
    else:
        selected_id=st.selectbox('Empresa',range(len(filtered)),format_func=lambda i:filtered[i]['company'],key='admin_company_detail')
        render_result(filtered[selected_id],'admin_detail')
    with st.expander('Ponderaciones y alcance del cálculo'):
        weights=[{'Dimensión':d['title'],'Máximo de referencia (puntos)':d['weight']} for d in filtered[0]['result']['dimensions']]
        st.dataframe(pd.DataFrame(weights),hide_index=True,width='stretch')
        st.write('El máximo es 91 puntos. Las medidas básicas orientan la prioridad de protección, sin constituir requisitos de incorporación a la Iniciativa.')
        st.write('No se calculan brechas salariales, cobertura de formación, eficacia de canales o ejecución del plan sin los datos específicos que requieren esos indicadores.')


def main() -> None:
    global st,pd,go
    import streamlit as st
    import pandas as pd
    import plotly.graph_objects as go
    st.set_page_config(page_title='Dashboard Turismo Violeta',page_icon='📊',layout='wide')
    public_css();render_header()
    url=resolve_source_url(get_secret('KOBO_DATA_URL'));token=get_secret('KOBO_TOKEN')
    @st.cache_data(ttl=300,show_spinner=False)
    def load_data_from_source(source_url: str,source_token: str):return load_source_uncached(source_url,source_token)
    try:
        with st.spinner('Cargando respuestas de Kobo...'):df,_=load_data_from_source(url,token)
    except Exception:
        # Never expose request headers, token, configured URL or raw payloads.
        st.error('No se pudo cargar la fuente de respuestas. Revisar la configuración, los permisos y el formato de exportación.');return
    if df.empty:st.info('La fuente de Kobo todavía no devuelve respuestas.');return
    records=records_from_frame(df)
    custom_name=get_secret('COMPANY_COLUMN')
    if custom_name:
        col=find_field_column(df,custom_name)
        if col:
            for r in records:
                if not company_name(r):r['nombre_legal']=r.get(col)
    entries=analyze_latest(records)
    section=st.radio('Navegación principal',['Consulta por empresa','Resumen público','Panel administrativo'],horizontal=True,label_visibility='collapsed',key='main_navigation')
    if section=='Consulta por empresa':render_company_view(entries)
    elif section=='Resumen público':render_public_summary(entries,len(records))
    else:render_admin_dashboard(entries,records)


if __name__=='__main__':
    main()

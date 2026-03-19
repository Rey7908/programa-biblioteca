"""
Sistema de Biblioteca - Instituto Nacional
Dr. Pedro Miguel Rivera Damas
"""

import tkinter as tk
from tkinter import ttk, messagebox, filedialog
from PIL import Image, ImageTk
import os
import sqlite3
from datetime import date, timedelta
try:
    import openpyxl
    _HAS_OPENPYXL = True
except ImportError:
    _HAS_OPENPYXL = False

C_NAVY      = "#1a2744"
C_GOLD      = "#b8962e"
C_GOLD_LT   = "#d4af50"
C_GOLD_BTN  = "#c8a435"
C_BLUE_BAR  = "#6b8fc4"
C_BG        = "#e8eaed"
C_WHITE     = "#ffffff"
C_TEXT_GRAY = "#7a7a7a"
C_ROW_ODD   = "#f0f3f8"
C_ROW_EVEN  = "#ffffff"
C_ROW_SEL   = "#d6e4f7"

SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
def resource(f): return os.path.join(SCRIPT_DIR, f)
DB_FILE = os.path.join(SCRIPT_DIR, 'biblioteca.db')

# 867 libros - generado desde Libro1.xlsx
INVENTARIO = [
    ("000-001-001","Catalogo Health Care","Richard Carczak","Ferturing Life form","Laberinto","$7.00",1,"$7.00"),
    ("000-002-002","Espace cahier Dèxercese","Guy Caselle","Machette","Francia","$10.00",1,"$10.00"),
    ("000-003-004","Todo sobre la tecnica de Dibujo","Rafael Marall","Parramon","España","$15.00",2,"$30.00"),
    ("000-005-005","Diccionario Educativo Juvenil","","LAUROUSE","Mexico","$8.00",1,"$8.00"),
    ("000-006-006","Enciclopedia Estudiantil","Dr. Aland Isaccs","LAUROUSE","Barcelona","$10.00",1,"$6.00"),
    ("000-007-008","Apreciacion y expresion plastica","Fernando Lopez","Santillana","El Salvador","$5.00",2,"$10.00"),
    ("000-009-009","Manual para la presentacion","Corina Schmelkes","OXFORD","Mexico","$5.00",1,"$5.00"),
    ("000-010-010","Como redactar Textos para el aprendizaje","Manuel Chabolfa Roman","Trillas","Mexico","$5.00",1,"$5.00"),
    ("000-011-011","Mactools","","Central Point","Canada","$5.00",1,"$5.00"),
    ("000-012-012","El ABC de Word Perfect para Windows","Alan R. Neibaur","Ventura","El Salvador","$5.00",1,"$5.00"),
    ("000-013-014","Televicion: la noticia se cuenta","Soledad Puente","Alfaomega","Mexico","$7.00",2,"$14.00"),
    ("000-015-015","Enciclopedia Estudiantil","Nicolas Bevan","LAUROUSE","Mexico","$30.00",1,"$30.00"),
    ("000-016-027","Gran Enciclipedia Rial","Pascal -Blaise","Ediciones Rial","España","$35.00",12,"$420.00"),
    ("000-028-028","Metologia de la investigacion","Frida Ortriz","Limusa","Mecico","$5.00",1,"$5.00"),
    ("000-029-029","Pasos para hacer una investigacion","Eladio Zacarrias","ROXSIL","El Salvador","$3.00",1,"$3.00"),
    ("000-030-030","Accion y Ideologia","Ignacio Marti-Barro","UCA Esitores","El Salvador","$5.00",1,"$5.00"),
    ("000-031-031","Como hacer una tesis de graduacion","Gilberto Bonilla","UCA Esitores","El Salvador","$5.00",1,"$5.00"),
    ("000-032-032","MS-DOS 6","Klemens Mai","Computec Editorial","Mexico","$4.00",1,"$4.00"),
    ("000-033-033","100 trucos para aprender hablar y escribir","Sofia Garcia Ruiz","Serilibros","Madrid","$10.00",1,"$10.00"),
    ("000-034-037","Ortografia para secundaria","Miguel Antonio","ESPASA","Mexico","$5.00",4,"$20.00"),
    ("000-038-038","Ortografia","Javier Ibañez","","El Salvador","$4.00",1,"$4.00"),
    ("000-039-039","Ortografia Ejercicios","Rosa Masria Rosas","PHH","Londres","$4.00",1,"$4.00"),
    ("000-040-040","Para Escribir mejor","Ana Maria Marquez","Limusa","mexico","$4.00",1,"$4.00"),
    ("000-041-042","Como redactar un tema","Umberto Eco","","Barcelona","$3.00",2,"$6.00"),
    ("000-043-043","Didactica de lenguaje","Ricardo Ruben","Arbriluna","El Salvador","$4.00",1,"$4.00"),
    ("000-044-044","Programas Escuela Saludable","Ministerio de Educacion","Ministerio de Educacion","El Salvador","$3.00",1,"$3.00"),
    ("000-045-045","Manual para presentacion de proyectos","Corina Schmelkes","OXFORD","Mexico","$5.00",1,"$5.00"),
    ("000-046-047","Composicion","Jorge A. Mesetas","Escolares","España","$5.00",2,"$10.00"),
    ("000-048-049","Gramatica Estructural","Helena Beristain","Limusa","Mecico","$6.00",2,"$12.00"),
    ("000-050-051","Metodo de Analisis Tecnica y Figuras","Consuelo Roque","Mazati","El Salvador","$3.00",2,"$6.00"),
    ("000-052-052","Noticia de un secuestro","Gabriel Marquez","Norma","Barcelona","$4.00",1,"$4.00"),
    ("000-053-054","Manual de Etimologia","Camacho","Limusa","Mexico","$3.00",2,"$6.00"),
    ("000-055-055","Diccionario Manual","Ramon Garcia","LAUROUSE","Mexico","$10.00",1,"$10.00"),
    ("000-056-057","Milenio Enciclopedia","Jairo Camacho","Educar Cultura","Colombia","$20.00",2,"$40.00"),
    ("000-058-059","Atlas Suprema del cuerpo y la vida","Ramon Supona",".-----","Barcelona","$25.00",2,"$50.00"),
    ("000-060-060","Guias parramon para empezar a pintar aceprior","Fermanda Canal","Parramon","España","$15.00",1,"$15.00"),
    ("000-061-062","Ejercicios pacramon Palsafe","Fernanda Canal","Parramon","España","$10.00",2,"$20.00"),
    ("000-063-086","Programas de Estudios de 1º año","Ministerio de Educacion","Ministerio de Educacion","El Salvador","$10.00",24,"$240.00"),
    ("000-087-100","Nueva Enciclopedia Tematica","","Editorial Cumbre","Mexico","$15.00",14,"$210.00"),
    ("000-101-102","Enciclopedia de los animales","Jorge Airques","ESPASA","España","$15.00",2,"$30.00"),
    ("000-103-103","Larousse enciclopedia, Estudiantil","Nicholas Bevan","Larouse","Mexico","$20.00",1,"$20.00"),
    ("000-104-104","Estudios de las civilizaciones occidentales","Julan B. Harrisum","Mc Graw- Hill","Mexico","$15.00",1,"$15.00"),
    ("000-105-105","Guias Didfacticas de Educacion",".------","Ministerio de Educacion","El Salvador","$10.00",1,"$10.00"),
    ("000-106-110","Guias de Educacion Artistica",".------","Reformas Education","El Salvador","$10.00",5,"$50.00"),
    ("000-111-111","Bot SE III TIDS TIZADS","Dick Anderse","Mc Graw- Hill","Mexico","$10.00",1,"$10.00"),
    ("000-112-112","Ejercicios Parramos Dibujo","Fernanda Canal","Parramon","","$5.00",1,"$5.00"),
    ("000-113-113","PAES","Hilda Alvarez",".------","El Salvador","$8.00",1,"$8.00"),
    ("000-114-115","Las bifrotecas en educacion Nedra","Ana Evelin de Lova",".------","El Salvador","$8.00",2,"$16.00"),
    ("000-116-116","Educacion Media Zecnica","Ana Evelyn de Lova","Ministerio de Educacion","El Salvador","$2.00",1,"$2.00"),
    ("000-117-117","Manual de capacitacion para maestros","David Argueta","","El Salvador","$10.00",1,"$10.00"),
    ("000-118-118","Guia de Diagnosticos y Servicios","","DELL","Laberinto","$10.00",1,"$10.00"),
    ("000-119-119","Merriam Wbetes Collegiate Dictionary","","Jentlt Edition","","$15.00",1,"$15.00"),
    ("000-120-121","Servicio Social Estudiantil","","","El Salvador","$8.00",2,"$16.00"),
    ("000-122-122","Programa de capacitacion en salud","","Ministerio de Educacion","El Salvador","$8.00",1,"$8.00"),
    ("000-123-124","World Tapestries","Amy Jolin","","","$9.00",2,"$18.00"),
    ("000-125-126","Ejerciciosn parramon Flores","Fernanda Canal","Parramon","Espana","$3.00",2,"$6.00"),
    ("000-127-127","Paes 2005","","DNME","El Salvador","$8.00",1,"$8.00"),
    ("000-128-128","Como saber su hijo anda en moral","Daysi Erazo","","","$5.00",1,"$5.00"),
    ("000-129-129","Comunicación Familiar y Armonia","Daysi Erazo","","","$5.00",1,"$5.00"),
    ("000-130-130","Comprendiendo los fenomenos","","Ministerio de Educacion","El Salvador","$8.00",1,"$8.00"),
    ("000-131-131","Programas de estudio","Ministerio de Educacion","MAYA","El Salvador","$2.00",1,"$2.00"),
    ("000-132-132","Guia metodologia de ciencias","Ministerio de Educacion","MAYA","El Salvador","$2.00",1,"$2.00"),
    ("000-133-133","Programa de estudio","Ministerio de Educacion","MAYA","El Salvador","$2.00",1,"$2.00"),
    ("000-134-134","El pequeño libro","Florentin Melendez","MAYA","El Salvador","$2.00",1,"$2.00"),
    ("000-135-174","Manual de usuario sistemas basados","","HACER","Mexico","$2.00",40,"$80.00"),
    ("000-175-177","Manual de usuario de Windows","","Grupo Windows","","$3.00",3,"$9.00"),
    ("000-178-178","Sistema Operativo","Rebeca Thomas","Ausborno","Mexico","$3.00",1,"$3.00"),
    ("000-179-180","Diccionario de Computacion","","Trillas","Mexico","$3.00",2,"$6.00"),
    ("000-181-181","Como interpretar Balances","","Luisa","Mexico","$2.00",1,"$2.00"),
    ("000-182-182","Fox Pro para Dos","Rafael Aguilar","","El Salvador","$2.00",1,"$2.00"),
    ("000-183-183","Guia de Fox pro MS-DOS","Sal Ricciardi","Mc Graw- Hill","Mexico","$4.00",1,"$4.00"),
    ("000-184-185","Marketing Internacional Avanzado","Josep Bertran","Mc Graw- Hill","Mexico","$10.00",2,"$20.00"),
    ("000-186-186","Almancenes Planeacion y crananciazion","Alfonso Garcia","Trillas","Mexico","$3.00",1,"$3.00"),
    ("000-187-189","Ms- Dos","","","U.S.A","$2.00",3,"$6.00"),
    ("000-190-190","World Zapostres Amy Jolin","Amy Jolin","Eiote Jearon","U.S.A","$2.00",1,"$2.00"),
    ("000-191-191","Microsoft Office 97","Joe Kraymark","PHH","Mecico","$15.00",1,"$15.00"),
    ("000-192-193","Diccionario de Dudas de Lenguas Españolas","Manuel Seco","ESPASA","España","$10.00",2,"$20.00"),
    ("000-194-195","Diccionario de sinonimos de Español","Concepcion Maldonado","SM","España","$10.00",2,"$20.00"),
    ("000-196-197","Diccionario de sinonimos de Español","Manuel Seco","ESPACA","España","$12.00",2,"$24.00"),
    ("000-198-200","Para distribucion con Windows Manuel","","Microsoft Corporal","","$15.00",3,"$45.00"),
    ("000-201-201","Manual de usuario sistema","","HACER","Mexico","$5.00",1,"$4.00"),
    ("000-202-202","Acervien IID, 33D,35DL, 34T, 34TL","","Enerqy Espa","","$3.00",1,"$3.00"),
    ("000-203-204","Microsoft MS-DOS","","Microsoft Corporal","","$5.00",2,"$10.00"),
    ("000-205-205","Almacenes planeacion organización","Alfonso Garcia","Trillas","Mexico","$8.00",1,"$5.00"),
    ("000-206-206","Guia completa de Microsoft Foxpro","Antonio Garcia","Mc Graw- Hill","Mexico","$8.00",1,"$8.00"),
    ("000-207-207","Centro profesional de computacion","Rafael Aguilar","Fox pro","","$10.00",1,"$10.00"),
    ("000-208-208","Como Interpretar Balances","","Limusa Ivorrega","mexico","$8.00",1,"$8.00"),
    ("000-209-209","Nuevo diccionario de computacion","Pedro Amaya","Trillas","Mexico","$9.00",1,"$9.00"),
    ("000-210-213","Mantenimiento para la evaluacion","","Ministerio de Educacion","El Salvador","$8.00",4,"$32.00"),
    ("000-214-214","Juventud y cultura Politica","Guillermo Padilla","Flacso","El Salvador","$8.00",1,"$8.00"),
    ("000-215-215","Convenio en la orilla","Wim Salvaje","Flacso","El Salvador","$3.00",1,"$3.00"),
    ("000-216-216","Computadoras en accion","Johhn O. E. Clark","Bruguera","España","$3.00",1,"$3.00"),
    ("000-217-222","Psicologia de la Adolescencia","Jose Melgar","OXCELOTLAN","El Salvador","$5.00",6,"$30.00"),
    ("000-223-223","Etica teorica y aplicación","Fago They","Mc Graw- Hill","Mexico","$8.00",1,"$8.00"),
    ("000-224-224","Teorias de la personalidad","N.S. Dicaprio","Mc Graw- Hill","Mexico","$8.00",1,"$8.00"),
    ("000-225-239","Evaluacion al Servicio del Aprendizaje y del desarrollo","MINED","Talleres ALBACROMES","El Salvador","$5.00",15,"$75.00"),
    ("100-001-001","Psicologia del desarrollo de la infancia y adolescencia","Diane E. Pappalia","Mc Graw- Hill","Mexico","$20.00",1,"$20.00"),
    ("100-002-002","Teoria de la Personalidad","N.S. Dicaprio","Mc Graw- Hill","Mexico","$5.00",1,"$5.00"),
    ("100-003-003","Adolescencia","Grinde","Limusa","Mexico","$2.00",1,"$2.00"),
    ("100-004-004","Disciplina en el aula","Diry Ramirez","UCA Esitores","El Salvador","$3.00",1,"$3.00"),
    ("100-005-005","Psicologia del desarrollo","Julia C. Berryman","Manuel Moreno","Bogota","$3.00",1,"$3.00"),
    ("100-006-006","Comunicación Humana","Albert Silverstein","Trillas","Mexico","$4.00",1,"$4.00"),
    ("100-007-007","Psicologia y problemas sociales","Antony Gale","Limusa","Mecico","$5.00",1,"$5.00"),
    ("100-008-008","Sociologia General","Zoila de Innocenti","UCA Esitores","El Salvador","$5.00",1,"$5.00"),
    ("100-009-009","Alcoholicos Anonimos","Bill","","Mexico","$3.00",1,"$3.00"),
    ("100-010-012","Filosofia I","Jose Melgar","OXCELOTLAN","Mexico","$5.00",3,"$15.00"),
    ("100-013-013","Introduccion a la practica de la filosofia","Antonio Gonzalez","UCA Esitores","El Salvador","$5.00",1,"$5.00"),
    ("100-014-014","Etica Profesional","Jose Melgar Brizuela","OXCELOTLAN","El Salvador","$5.00",1,"$5.00"),
    ("100-015-015","Conocimiento Sexual para adolescentes","Eric W. Johnson","Horme","Argentina","$2.00",1,"$2.00"),
    ("100-016-016","Desarrollo Psicologico","Graces J. Craig","PHH","Mexico","$20.00",1,"$20.00"),
    ("100-017-017","Psicologia","Chales G. Morris","PHH","Mexico","$20.00",1,"$20.00"),
    ("100-018-018","Filosofia de la realidad historica","Ignacion Ellacuria","UCA Esitores","El Salvador","$4.00",1,"$4.00"),
    ("100-019-024","Derechos de la Mujer","ED-UCA","UCA Esitores","El Salvador","$2.00",6,"$12.00"),
    ("100-025-031","Como correguir a nuestros hijos","Daysi Mirian","","El Salvador","$2.00",7,"$14.00"),
    ("100-032-033","Prevencion del uso indevido de drogas","Edith Massun","Trillas","Mexico","$6.00",2,"$12.00"),
    ("100-034-034","Se buscan jovenes","Aida Arguello","Flacso","El Salvador","$5.00",1,"$5.00"),
    ("100-035-035","Temas claves para el plan de nacion","Carlos Umaña Cerna","Talleres Graficos UCA","El Salvador","$8.00",1,"$8.00"),
    ("100-036-036","Las drogas y sus efectos","Pablo Isaias Cruz","Trillas","Mexico","$9.00",1,"$9.00"),
    ("100-037-037","Educacion sexual para adolescentes","Eric W. Johnson","Lumen","Argentina","$5.00",1,"$5.00"),
    ("100-038-039","La familia ante las drogas","Rafael Velasco","Trillas","Mexico","$7.00",2,"$14.00"),
    ("100-040-040","Valores educativos","Ernesto Payes","S.Y.D Impresores","El Salvador","$6.00",1,"$6.00"),
    ("300-001-003","Democracia de Genero","Angela Meentzen","Fundacion Heinich","El Salvador","$4.00",3,"$12.00"),
    ("300-004-004","Los Partidos Politicos en El Salvador","Alfredo Burgos","Equipo Maiz","El Salvador","$4.00",1,"$4.00"),
    ("300-005-005","Derecho Mercantil y Fiscal","Alejandro Ramirez","Limusa","Mexico","$4.00",1,"$4.00"),
    ("300-006-007","Lucha en las masas en El Salvador","Mario Lungo","UCA Esitores","El Salvador","$3.00",2,"$6.00"),
    ("300-008-008","Estadistica Simplificada","Luis Castilla","Trillas","Mexico","$6.00",1,"$6.00"),
    ("300-009-009","Las obligaciones Juridico, Contable de los comerciantes en El Salvador","Ricardo Mendoza Orantes","Editorial Juridica de el Salvador","El Salvador","$5.00",1,"$5.00"),
    ("300-010-010","Estado municipal de la infancia","Carol Belamy","UNICEF","El Salvador","$5.00",1,"$5.00"),
    ("300-011-012","Estadistica para administracion y economia","Robert D. Mason","Alfaomega","Colombia","$10.00",2,"$20.00"),
    ("300-013-015","Ciencias sociales","Francisco Antonio","","El Salvador","$4.00",3,"$12.00"),
    ("300-016-016","la economia salvadoreña final del siglo","Robert Rivera","Flasco","El Salvador","$9.00",1,"$9.00"),
    ("300-017-021","Ley de impuesto sobre la renta","Ricardo Mendoza","Editorial Juridica","El Salvador","$5.00",5,"$25.00"),
    ("300-022-022","Codigo de comercio Reformado","Luis Vasquez Lopez","Editorial Lis","El Salvador","$4.00",1,"$4.00"),
    ("300-023-025","Impacto Fiscal del tratado de libre comercio","Jose Luis Agueta","CELCOM","El Salvador","$3.00",3,"$9.00"),
    ("300-026-026","calidad integral empresarial e institucional","Mercado Ramirez","LIMUSA","Mexico","$3.00",1,"$3.00"),
    ("300-027-028","Terremoto social en El Salvador","Porfidio  Barba","Heinrich Boil","El Salvador","$4.00",2,"$8.00"),
    ("300-029-029","Terremoro en San Salvador","Porfidio  Barba","Concultura","El Salvador","$4.00",1,"$4.00"),
    ("300-030-032","Restro de la Revolucion","Rosert. Armstrong","UCA Esitores","El Salvador","$4.00",3,"$12.00"),
    ("300-033-033","El conflicto de Honduras y El Salvador","James Rowles","UCA Esitores","El Salvador","$4.00",1,"$4.00"),
    ("300-034-037","Introduccion a los Social","Jose Luis Colomer","Laberinto","España","$4.00",4,"$16.00"),
    ("300-038-038","Recopilaciones de leyes laborales","Ricardo Mendoza","UCA Esitores","El Salvador","$5.00",1,"$5.00"),
    ("300-039-039","Constitucion de la republica de El Salvador","Felix Garcia","","El Salvador","$5.00",1,"$5.00"),
    ("300-040-042","Constitucion de la republica de El Salvador","Asamblea Legislativa","","El Salvador","$4.00",3,"$12.00"),
    ("300-043-044","Constitucion de la republica de El Salvador  1983","Organo Judicial","UTE","El Salvador","$5.00",2,"$10.00"),
    ("300-045-045","Codigo de Familia","Alfredo Felix","AHORA","El Salvador","$4.00",1,"$4.00"),
    ("300-046-046","Drecreto 677 Codigo de Familia","UNICEF","","El Salvador","$3.00",1,"$3.00"),
    ("300-047-048","El capitalismo en la Era de la Globalizacion","Samir Amin","PAIDOS","Mexico","$4.00",2,"$8.00"),
    ("300-049-050","Historias Prohibidas del Pulgarcitro","Roque Dalton","UCA Esitores","El Salvador","$5.00",2,"$10.00"),
    ("300-051-052","El salvador 1932","Thomas R. Anderson","CONCULTURA","El Salvador","$6.00",2,"$12.00"),
    ("300-053-053","El origen de la familia a la propiedad privada y el estado","F. Engels","","Alemania","$3.00",1,"$3.00"),
    ("300-054-054","El Estado","Zamoro Ruben","UCA Esitores","El Salvador","$4.00",1,"$4.00"),
    ("300-055-056","El sida lo que todos debemos saber","Luis Vcardenas Bravo","Trillas","Mexico","$4.00",2,"$8.00"),
    ("300-057-061","Historia de El Salvador","Ministerio de Educacion","","El Salvador","$5.00",5,"$25.00"),
    ("300-062-062","Estudios de la Civilizacion ocidentales","Richard e. Sullivar","MC. Graw Hill","Mexico","$6.00",1,"$6.00"),
    ("300-063-063","La constitucion","Ministerio de Educacion","UCA Esitores","El Salvador","$2.00",1,"$2.00"),
    ("300-064-066","Democracia de Genero una propuesta Inclusica","Astelarra Judith","","Amerca Central","$3.00",3,"$9.00"),
    ("300-067-070","Globalizacion de la economia","Juaquin Arriola","UCA Esitores","El Salvador","$3.00",4,"$12.00"),
    ("300-071-072","La internacional Comunista y la revolucion Latinoamericana","Manuel Caballero","Nueva Sociedad","España","$3.00",2,"$6.00"),
    ("300-073-075","Catalogo de cuentas para Banco Financiero","Consejo Directivo de la supervicencia","","El Salvador","$4.00",3,"$12.00"),
    ("300-076-078","Ley de la corte de cuenta de la republica","Ricardo Mendoza","Editorial Juridica de el Salvador","El Salvador","$4.00",3,"$12.00"),
    ("300-081-084","Estudios Sociales de primer año de Bachillerato","Oscar A. Morales","UCA Esitores","El Salvador","$5.00",4,"$20.00"),
    ("300-085-087","Estudios Sociales de primer año de Bachillerato","Jose Armando Olivia","Editorial ESE","El Salvador","$5.00",3,"$15.00"),
    ("300-088-091","Estudios Sociales","Lic. Y Mastr. Jose Melgar","OXCELOTLAN","El Salvador","$5.00",4,"$20.00"),
    ("300-092-093","Capital social y artesania en El Salvador","Juan Pablo Perez","FLASCO","El Salvador","$2.00",2,"$4.00"),
    ("300-094-094","Comportamiento humano en el trabajo","Keith Davis","MC. Graw Hill","Mexico","$5.00",1,"$5.00"),
    ("300-095-095","Introduccion al sistema economico","Jose Rodolfo Lopez","","El Salvador","$3.00",1,"$3.00"),
    ("300-096-097","Un modelo de Empresa","Carlos Hermida","ACATI","Madrid","$3.00",2,"$6.00"),
    ("300-098-098","Socialismo al mercado","","DIANA","Mexico","$10.00",1,"$10.00"),
    ("300-099-099","Economia Mundial","Jaime R. Equeijo","MC. Graw Hill","Mecico","$5.00",1,"$5.00"),
    ("300-100-100","Globalizacion de la economia","Jaime R. Equeijo","MC. Graw Hill","Mexico","$2.00",1,"$2.00"),
    ("300-101-101","Economia","Paul A. Samuelson","MC. Graw Hill","Mexico","$25.00",1,"$25.00"),
    ("300-102-102","Mi pais El Salvador","Luis Vasquez Lopez","Editorial Lis","El Salvador","$5.00",1,"$5.00"),
    ("300-103-103","Manual de Historia Antigüedad","Rodolfo Cardenal","UCA Esitores","El Salvador","$20.00",1,"$20.00"),
    ("300-104-104","El Proceso Electoral","","FLACSO","El Salvador","$15.00",1,"$15.00"),
    ("300-105-106","El Salvador","Juan Mario Catellano","Editorial DPI","El Salvador","$4.00",2,"$8.00"),
    ("300-107-108","Declaraciones de pactos y derechos humanos","Luis Vasquez Lopez","Editorial Lis","El Salvador","$3.00",2,"$6.00"),
    ("300-109-110","Los derechos humanos","Jose Antonio","Laberinto","Madrid","$3.00",2,"$6.00"),
    ("300-111-112","Los derechos humanos en el siglo XXI","Roger- Droil","CARIA","Barcelona","$3.00",2,"$6.00"),
    ("300-113-114","Claves de la globalizacion","Jose Victor Agulai","Equpio Maiz","El Salvador","$5.00",2,"$10.00"),
    ("300-115-116","Que es la Justicia","Hans Kelsen","Editorial Ariel","Barcelona","$4.00",2,"$8.00"),
    ("300-117-117","Fundamentos de Markenting","William J. Staton","Mc Graw- Hill","Mexico","$10.00",1,"$10.00"),
    ("300-118-119","Politica y ciencia social","Lombardo Azcunaga","","","$3.00",2,"$6.00"),
    ("300-120-120","Reto con integracion- el reto despues d ela paz","Sarah Gammage","ELACSO","El Salvador","$3.00",1,"$3.00"),
    ("300-121-122","Derecho Procesal de Trabajo","","UCA Esitores","El Salvador","$5.00",2,"$10.00"),
    ("300-123-124","Codigo de Trabajo","Ricardo Mendoza","Editorial Juridica","El Salvador","$2.50",2,"$5.00"),
    ("300-125-125","Economia Salvadoreña al final del siglo","Roberto Rivas Campos","FLASCO","El Salvador","$5.00",1,"$5.00"),
    ("300-126-126","Economia","Paula Samuelson","MC. Graw Hill","Mexico","$30.00",1,"$30.00"),
    ("300-127-127","Administracion una prespectiva Global","Herold Koontz","MC. Graw Hill","Mexico","$25.00",1,"$25.00"),
    ("300-128-128","Derechos de la infancia y adolescencia","Joaquin Samayoa","UCA Esitores","El Salvador","$10.00",1,"$10.00"),
    ("300-129-130","Ley general de Educacion","","Editorial Reformas","El Salvador","$5.00",2,"$10.00"),
    ("300-131-132","Ley de la carrera docente","","Editorial Reformas","El Salvador","$5.00",2,"$10.00"),
    ("300-132-141","Estudios Sociales y Civica Metodologia 1","Ministerio de Educacion","Ministerio de Educacion","El Salvador","$10.00",10,"$100.00"),
    ("300-142-151","Estudios Sociales y Civica Metodologia 2","Ministerio de Educacion","Ministerio de Educacion","El Salvador","$10.00",10,"$100.00"),
    ("300-152-206","Estudios Sociales y Civica de 1º Año Bachillerato","Ministerio de Educacion","Ministerio de Educacion","El Salvador","$10.00",55,"$550.00"),
    ("300-209-269","Estudios Sociales y Civica de 2º Año de Bachillerato","Ministerio de Educacion","Ministerio de Educacion","El Salvador","$10.00",61,"$610.00"),
    ("300-270-270","Teoria de la comunicación","Isamael","Limusa","Mecico","$3.00",1,"$3.00"),
    ("300-271-271","Estudios Sociales de 1º año de Bachillerato","Rosa Margarita Motalbo","Santillana","El Salvador","$15.00",1,"$15.00"),
    ("300-272-273","Contitucion Explicada","Autor no registrado","Editorial no Regristada","El Salvador","$3.00",2,"$6.00"),
    ("300-274-274","Politica y Ciencias Sociales","Autor no registrado","Editorial no Regristada","El Salvador","$3.00",1,"$3.00"),
    ("300-275-275","Acuerdos de Paz El Salvador","Autor no registrado","Editorial no Regristada","El Salvador","$3.00",1,"$3.00"),
    ("300-276-277","El Salvador del conflicto","Oscar Martinez Peñate","Nuevo enfoque","El Salavador","$4.00",2,"$8.00"),
    ("300-294-295","Diccionario de opinion publica","Mina Piekarewiez Sigal","Grijalbo","Mexico","$5.00",2,"$10.00"),
    ("300-296-296","Historia universal contemporanea","Javier Paredes","Ariel","España","$7.00",1,"$7.00"),
    ("300-297-297","Construyendo la democracia","Thomas Long","Equipo de  crea","El Salvador","$6.00",1,"$6.00"),
    ("300-298-298","El Salvador en numeros","Cesar Sencion Villalona","Algiers Impresores","El Salvador","$8.00",1,"$8.00"),
    ("300-299-299","Del socialismo al mercado","Luis Pazos","Editorial Diana","Mexico","$5.00",1,"$5.00"),
    ("300-300-300","El Salvador heridas que no cierran","Ruben Zamora R.","Flacso","El Salvador","$4.00",1,"$4.00"),
    ("300-301-301","Mestizaje, poder y sociedad","Ana Margarita Gomez","Flacso","El Salvador","$6.00",1,"$6.00"),
    ("300-302-303","El Salvador sociologia general","Oscar Martinez Peñate","Nuevo Enfoque","El Salvador","$7.00",2,"$14.00"),
    ("300-304-304","Pobreza y desigualdad en los paises desarrollados","Juan Romero Gonzales","Sintesis","España","$6.00",1,"$6.00"),
    ("300-305-305","Zona de construcion del conocimiento","Newman Graffin Cole","Eidciones morata","España","$7.00",1,"$7.00"),
    ("300-306-306","La vida en venta trsgenicos patentes","Corinna Heineke","Henrich Boll","El Salvador","$8.00",1,"$8.00"),
    ("300-307-307","Acuedos de paz en El Salvador","Ministerio de Educacion","MINED","El Salvador","$6.00",1,"$6.00"),
    ("300-308-308","Civismo, urbanidad y valores humanos","Ignacio Addon Montenegro","Magisterio","Colombia","$4.00",1,"$3.00"),
    ("300-309-310","Leer nos hace rebeldes","Henrich Boll","Boll","El Salvador","$5.00",2,"$10.00"),
    ("300-311-311","Plataforma politica de juventud","A.J.C","Aseal","El Salvador","$9.00",1,"$9.00"),
    ("300-312-313","Los herederos de farabundo","Jose Roberto Cea","Canoa Editores","El Salvador","$6.00",2,"$12.00"),
    ("300-314-315","El analisis de la realidad social","Manuel Garcio Ferrando","Alianza Editorial","España","$8.00",2,"$16.00"),
    ("300-316-316","Hacia la nueva justicia","Manuel Enrique Zavaleta","Multiples Consultores","El Salavador","$10.00",1,"$10.00"),
    ("300-317-318","Diccionario de sociologia","Salvador Ginner","Alianza Editorial","España","$7.00",2,"$14.00"),
    ("300-319-320","Poe- existencia","Arquimides Guillen","Concultura","El Salavador","$4.00",2,"$8.00"),
    ("300-321-321","Convencion sobre los derechos del niño","Junta Directiva de FESPAD","FESPAD Ediciones","El Salvador","$9.00",1,"$9.00"),
    ("300-323-323","El derecho al trabajo","PADHM","PDDH","El Salvador","$10.00",1,"$10.00"),
    ("300-324-324","Simbolos patrios de C.A","Francisco Espinosa","Dirrecion de publicacion","El Salvador","$5.00",1,"$5.00"),
    ("300-325-326","El Salvador historia minima","Erick Rivera Orellano","Universitaria","El Savador","$9.00",2,"$18.00"),
    ("300-327-327","Los simbolos patrios","Francisco Espinosa","Concultura","El Salvador","$7.00",1,"$7.00"),
    ("300-328-328","El desafio salvadoreño","Miguel Eduardo Araujo","FUSADEN","El Salvador","$10.00",1,"$10.00"),
    ("300-329-329","Carceles clandestinas en El Salavador","Ana Guadalupe Martinez","UCA Editores","El Salvador","$8.00",1,"$8.00"),
    ("300-330-336","Contexto Latinoamericano","","","El Salvador","$10.00",7,"$70.00"),
    ("300-338-339","Anuario Legislativo Tomo III","Laurence J. Gitman","Offset Ricaldone","El Salvador","$40.00",2,"$80.00"),
    ("300-340-340","Ley de proteccion integral de la niñez","Yuri Emilio Buaiz","Consejo Nacional","El Salvador","$20.00",1,"$20.00"),
    ("300-341-341","Inducion Social y Competitividad","Carolina Avalos","","El Salvador","$5.00",1,"$5.00"),
    ("300-342-342","Ley General de Prevencio de Riesgos","Ministerio de Trabajo","Miniterio de Trabajo","El Salavado","$5.00",1,"$5.00"),
    ("300-343-343","Recopilacion de Normatica de Niñez y Adolesxentes","CONNA    FIODM","CONNA","El Salvador","$5.00",1,"$5.00"),
    ("300-344-344","Constitucion de la Republica de El Salvador","Asamblea Lesgilativa","Asamblea Lesgilativa","El Salavdor","$5.00",1,"$5.00"),
    ("300-345-348","Historia del Organo Legislativo de la Republica de El Salvador Tomo: I,II,III, V","Gilberto Aguilar Aviles                                         Liliana de Aguilar","Junta Directiva Organo Legislativo Republica de El Salvador","El Salvador","$15.00",4,"$60.00"),
    ("300-249-250","Anexos I, II: Colección de decretos y ordenes de la Asamblea y Gobierno del estado al año 1831-1832","Gilberto Aguilar Aviles                                         Liliana de Aguilar","Junta Directiva Organo Legislativo Republica de El Salvador","El Salvador","$15.00",2,"$30.00"),
    ("300251-251","Guia de Procedimientos Basicos Para la formacion y legalizacion de una sociedad anonima en El Salvador","Lic. Antonio Gochez","Ediciones Constancia","El Salvador","$15.00",1,"$15.00"),
    ("300252-252","Contabilidad Financiera II Primera Edicion","Msc. Jose Noel Argueta Iglesias","Talleres Graficos UCA","El Salvador","$15.00",1,"$15.00"),
    ("300253-253","Analisis de Estados Financieros y Presupuestos 1º Edicion","Msc. Jose Noel Argueta Iglesias","Talleres Graficos UCA","El Salvador","$15.00",1,"$15.00"),
    ("300254-254","Contabilidad Financiera I 8º Edicion","Msc. Jose Noel Argueta Iglesias","Talleres Graficos UCA","El Salvador","$15.00",1,"$15.00"),
    ("300255-255","Contabilidad Especializadas en El Salvador Primera Edicion","Msc. Jose Noel Argueta Iglesias","Talleres Graficos UCA","El Salvador","$15.00",1,"$15.00"),
    ("300256-256","La Aplicación de los Impuestos IVA y Renta en las Empresas Salvadoreñas Aspectos Teoricos y Practicos","Msc. Jose Noel Argueta Iglesias","Talleres Graficos UCA","El Salvador","$15.00",1,"$15.00"),
    ("300257-257","Ley de etica gubernamental","","","","",1,""),
    ("300258-258","El sistema de ahorro para penciones","","","","",1,""),
    ("300259-259","Simbolos patrios de las naciones de centroamerica","","Direccion g. de publicasiones","","",1,""),
    ("300260-261","Democrasia de genero una propuesta inclusiva","","BULL","","",2,""),
    ("300262-262","Conviviendo en la Orilla","","Talleres graficos","","",1,""),
    ("300263-263","Ejercicios progresivos","","","","",1,""),
    ("300264-265","Ley de impuesto sobre la renta y sus tablas de retencion","","Juridica salvadoreña","","",2,""),
    ("300266-266","Taquigrafia pitman oro","","McGrow-Hll","","",1,""),
    ("300267-267","Cuaderno de trabajo para financiamiento","","Bueche","","",1,""),
    ("300268-268","Comosaber si su hijo anda en maras","","","","",1,""),
    ("300269-269","Comunicasion familiar y aritmetica","","","","",1,""),
    ("300270-270","Calidad integral empresarial y institusional","","Limusa Noriega","","",1,""),
    ("300271-271","Estado inicial de la infancia","","","","",1,""),
    ("300272-273","La juventudy las drogas","","TRILLAS","","",2,""),
    ("300274-276","Historia general de centroamerica","","Julio cesar pinto","","",3,""),
    ("300277-280","Estudios sociales y civica","","Cervicios educativos","","",4,""),
    ("300281-283","Estudios sociales primer año de bachillerato","","UCA","","",3,""),
    ("300284-289","Psicologia de la adolecencia","","Oxelotlan","","",6,""),
    ("300290-293","Psicologia de la adolesencia 1° año de bachillerato","","Servicios educativos","","",4,""),
    ("300294-294","Noticia de un secuestro","","Norma","","",1,""),
    ("300295-295","Administrasionde una perspectiva global","","Decima","","",1,""),
    ("300296-296","Etica teoria y aplicasion","","UCA","","",1,""),
    ("300297-298","Integrasion regional los limites del debate economico","","Boll","","",2,""),
    ("300299-299","Teorias de la personalidad","","DICAPRIO","","",1,""),
    ("300300-301","Manual de la presentasion de anteproyectos","","oxfor","","",2,""),
    ("300302-301","Recopilacion de Normatica de Niñez y Adolesxentes","","","","",0,""),
    ("400-001-001","Ecology Earth`s Living Rosourse","Science","Prentice Hall","U.S.A","$15.00",2,"$30.00"),
    ("400-002-005","Palabras Y Expresiones Claves del Ingles","","","U.S.A","$4.00",4,"$16.00"),
    ("400-006-008","Verbos Ingleses","","","U.S.A","$8.00",3,"$24.00"),
    ("400-009-012","Gramatica Ingles","","","U.S.A","$9.00",4,"$36.00"),
    ("400-013-013","Diccionario de Filosofia","","","U.S.A","$10.00",1,"$10.00"),
    ("400-014-014","dBase III","Dick Andersen","MG Gradw-Hill","U.S.A","$12.00",1,"$12.00"),
    ("400-015-015","Contemporany Com.","Maxine Hairston","Congress Catalog","U.S.A","$11.00",1,"$11.00"),
    ("400-016-016","Acerview","","Energy","U.S.A","$5.00",1,"$5.00"),
    ("400-017-020","American Pocket","","Laurousse","U.S.A","$6.00",4,"$24.00"),
    ("400-021-024","Diccionario Pocket","","Laurousse","U.S.A","$5.00",4,"$20.00"),
    ("400-025-025","Spanish Dictionary","","U. de Chicago","U.S.A","$7.00",1,"$7.00"),
    ("400-026-026","Gramy Spectrom","Ken Paterson","","U.S.A","$8.00",1,"$8.00"),
    ("400-027-027","Grammar Spectrum 3","Norma Coe","OXOFORD","U.S.A","$6.00",1,"$6.00"),
    ("400-028-028","Focus on Grammar","Irene E. Schaenbers","Longman","U.S.A","$8.00",1,"$8.00"),
    ("400-029-029","Gramma Express","Marjorie Puchs","Longman","U.S.A","$8.00",1,"$8.00"),
    ("400-030-030","ToolBox","Stanley Posset","Voluntad S. A","COLOMBIA","$6.00",1,"$6.00"),
    ("400-031-031","Fihsh","Dinorah Pous","Mc Graw- Hill","Nueva York","$7.00",1,"$7.00"),
    ("400-032-032","Thinking it through","Barbara Levadi","Globe Fearon","U.S.A","$6.00",1,"$6.00"),
    ("400-033-033","Englis Student`s Book","Patricia de Castrillon","Educar editores","COLOMBIA","$6.00",1,"$6.00"),
    ("400-034-034","New Parade 6","Joaquin Antonio","Longman","U.S.A","$6.00",1,"$6.00"),
    ("400-035-035","Getting Healthy and staying Healthy","Doris A. Baker","Globe Fearon","U.S.A","$6.00",1,"$6.00"),
    ("400-036-037","Student`s Book Level 2","Nancy Stanley","Macmillan","U.S.A","$6.00",2,"$12.00"),
    ("400-038-039","Advanced Learner`s Dictionary","Michael Ashby","OXOFORD","U.S.A","$10.00",2,"$20.00"),
    ("400-040-042","Spanish English Dictionary","","","El Salvador","$4.00",3,"$12.00"),
    ("400-043-043","Sholastic Dictionary","","Scholastic","U.S.A","$4.00",1,"$4.00"),
    ("400-044-044","Ingles Español Dictionary","Richard Jordana","Educar editores","COLOMBIA","$5.00",1,"$5.00"),
    ("400-045-055","Dictionary Ingles Español","Michael Marchet","Larouse","Mecico","$4.00",11,"$44.00"),
    ("400-056-056","False Friends Ingles Español","Glenn Dairagh","Stanley","España","$5.00",1,"$5.00"),
    ("400-057-057","Englis Grammar","Edwuar R. Rosset","Stanley","España","$5.00",1,"$5.00"),
    ("400-058-059","Refranes en Ingles","","Larouse","Mecico","$5.00",2,"$10.00"),
    ("400-060-060","Rhyming Dictionary","David Sheldon","Scholastic","U.S.A","$5.00",1,"$5.00"),
    ("400-061-062","Putting it in writing","Steven Otfinosley","Scholastic","U.S.A","$5.00",2,"$10.00"),
    ("400-063-076","Verbos Ingleses","","MCMXCV","Mexico","$4.00",14,"$56.00"),
    ("400-077-077","Haber Collins Dictionary Spanish","Jeremy Butterfield","STAFF","U.S.A","$4.00",1,"$4.00"),
    ("400-078-080","Collegiate Dictionary","Fredirick Mish","Contribus tors","U.S.A","$10.00",3,"$30.00"),
    ("400-081-081","Macmillan English Dictionary","","Bloomsabory","U.S.A","$10.00",1,"$10.00"),
    ("400-082-082","Critical Terms Literary Study","Frant Lentricchia","SECOND","U.S.A","$10.00",1,"$10.00"),
    ("400-083-083","Physical Science","Leonard Bernstein","Globe Fearon","U.S.A","$6.00",1,"$6.00"),
    ("400-084-092","You choice Nexto","Michael Downie","Richmond","Mexico","$6.00",9,"$54.00"),
    ("400-093-094","Real Time @merica 2","Susan Axbey","Richmond","Mexico","$6.00",2,"$12.00"),
    ("400-095-099","Real Time @merica 3","Sharon Buk","Richmond","Mexico","$6.00",5,"$30.00"),
    ("400-100-102","Real Time @merica 4","Susan Axbey","Richmond","Mexico","$6.00",3,"$18.00"),
    ("400-101-102","Englis Grammar in steps","David Bolton","Richmond","Meexico","$10.00",2,"$20.00"),
    ("400-103-104","Introducing the USA","Peter Murphy","Longman","U.S.A","$5.00",2,"$10.00"),
    ("400-105-106","Basic English Grammar","Betty Schrampfer","Longman","U.S.A","$10.00",2,"$20.00"),
    ("400-107-109","Can You Believe it?","Jann Huizenga","OXOFORD","U.S.A","$7.00",3,"$21.00"),
    ("400-110-120","Follow the teader Book I","R. Aquino","Richmond","U.S.A","$6.00",11,"$66.00"),
    ("400-121-122","Englis Grammar in steps","Betty Schramfer","Longman","U.S.A","$10.00",2,"$20.00"),
    ("400-123-123","Dictonary","Nicholas Rollin","Richmond","U.S.A","$15.00",1,"$15.00"),
    ("400-124-129","Programas de Estudios de Ingles","Ministerio de Educacion","","El Salvador","$7.00",6,"$42.00"),
    ("400-130-131","Beabetter Reader","Mila Banton Smith","Globe Book","U.S.A","$7.00",2,"$14.00"),
    ("400-132-135","Super Goal","Manuel dos Santos","Mc Graw- Hill","U.S.A","$7.00",4,"$28.00"),
    ("400-136-140","American Your Turn","Juan Manuel Jimenez","Richmond","U.S.A","$7.00",5,"$35.00"),
    ("400-141-142","Spectrum Studen  Book 2B","Roberto de Vicq","Regents","U.S.A","$7.00",2,"$14.00"),
    ("400-143-143","Helpto Save the World","Robert Allen","","U.S.A","$7.00",1,"$7.00"),
    ("400-144-145","Spectrum Studen  Book 3D","Roberto de Vicq","Regents","U.S.A","$7.00",2,"$14.00"),
    ("400-146-147","Spectrum Studen Book 4A","Roberto de Vicq","Regents","U.S.A","$7.00",2,"$14.00"),
    ("400-148-149","Spectrum Studen Book  5","Roberto de Vicq","Regents","U.S.A","$7.00",2,"$14.00"),
    ("400-150-151","Move Alone","Judy Garton","ANAYA","U.S.A","$6.00",2,"$12.00"),
    ("400-152-153","You choice Nexto Student`S Book I","Michael Downie","Richmond","U.S.A","$6.00",2,"$12.00"),
    ("400-154-155","Word By Word Primary","Stevens Molinsky","Longman","U.S.A","$7.00",2,"$14.00"),
    ("400-156-158","Spectrum Book 1B","Roberto de Vicq","Regents","U.S.A","$7.00",3,"$21.00"),
    ("400-159-159","Word by word Basic Picture Dictionary","Steven Molinsky","Longman","U.S.A","$4.00",1,"$4.00"),
    ("400-160-160","Exploring American Citizenship","Johh R. O`connor","Globe Book","New Jersey","$5.00",1,"$5.00"),
    ("400-161-161","Basic English Work Book","Emily Hut Chinson","Globe Fearon","New Jersey","$5.00",1,"$5.00"),
    ("400-162-162","Hear My Voice","Laurin King","Addison Wesley","","$7.00",1,"$7.00"),
    ("400-163-163","One Way Relationships","Alfred H. Ells","Thomas Nelson","Canada","$7.00",1,"$7.00"),
    ("400-164-164","1.2.3. The Pocket Refornce","Mary Camp Hell","Mc Graw- Hill","Mecico","$3.00",1,"$3.00"),
    ("400-165-166","Dynamic Earth","Science","Prentice Hall","U.S.A","$15.00",2,"$30.00"),
    ("400-167-168","The Naturale off Science","Science","Prentice Hall","U.S.A","$15.00",2,"$30.00"),
    ("400-169-169","QuatroPro","","Borland","U.S.A","$4.00",1,"$4.00"),
    ("400-170-170","Lenguaje y Literatura de 1º año de bachillerato","Rosa Maria Montalbo","Santillana","El Salvador","$10.00",1,"$10.00"),
    ("400-171-174","Diccionario Economico Comercial","","","U.S.A","$5.00",4,"$20.00"),
    ("400-175-177","Vocavulario Tecnico Cientifico","","","U.S.A","$7.00",3,"$21.00"),
    ("400-178-178","Programa de Estudio L.L","Ministerio de Educacion","MINED","El Salvador","$7.00",1,"$7.00"),
    ("400-179-179","Lenguaje Yy Literatura","Alejandro Montoya","Grupo Mega","El Salvador","$6.00",1,"$6.00"),
    ("400-180-180","PAES 2011","Ministerio de Educacion","MINED","El Salvador","$9.00",1,"$9.00"),
    ("400-181-181","Creatividad Lingüística","Mauro Rodriguez Estrada","Editorial Pax Mexia","Mexico","$5.00",1,"$5.00"),
    ("400-182-183","Literatura Colonial","Elizabeth Evans","UCA Editores","El Salvador","$4.00",2,"$8.00"),
    ("400-184-185","La antigüedad de occidente","Elizabeth Evans","UCA Editores","El Salvador","$4.00",2,"$8.00"),
    ("400-186-187","La antigüedad americana","Elizabeth Evans","UCA Editores","El Salvador","$4.00",2,"$8.00"),
    ("400-188-188","Imago lengua Española","Mercedes Rubio","Santillana","El Salvador","$4.00",1,"$4.00"),
    ("400-189-189","Español 9","","Santillana","El Salvador","$5.00",1,"$5.00"),
    ("400-190-191","Gramatica de la lengua Española","Emilio Marcos","ESPASA","España","$5.00",2,"$10.00"),
    ("400-191-196","Comunicando serie de Españo I","Roxana Cordero","FARBEN","Costa Rica","$7.00",6,"$42.00"),
    ("400-197-198","Formacion en palabras en Español","Mervyn F. Lane","CATEDRA","Madrid","$4.00",2,"$8.00"),
    ("400-199-200","El español de America","John M. Lipski","CATEDRA","Madrid","$5.00",2,"$10.00"),
    ("400-201-201","Lengua Catellana y Literatura","Luis Iglesias","MC. Graw Hill","Mecico","$5.00",1,"$5.00"),
    ("400-202-202","Español y Lietartura","Luis Carlos","Santillana","El Salvador","$7.00",1,"$7.00"),
    ("400-203-203","Lenguaje y Literatura 9","Evelyn Escobar","Santillana","El Salvador","$7.00",1,"$7.00"),
    ("400-204-205","Lengua Catellana y Literatura","F. Lazaro Carreter","AMAYA","Madrid","$7.00",2,"$14.00"),
    ("400-206-206","Lenguaje Español","Jorge Ruedas","Santillana","El Salvador","$15.00",1,"$15.00"),
    ("400-207-208","Lengua Catellana y Literatura Propuesta didactica","F. Lazaro Carreter","AMAYA","Madrid","$7.00",2,"$14.00"),
    ("400-209-210","What A. Life! Store is of Amaxzine","Milanda","Longman","U.S.A","$6.00",2,"$12.00"),
    ("500-001-002","Quimica Organica","G.Devore","Publicaciones cultural","Mexico","$20.00",2,"$40.00"),
    ("500-003-003","quimica elemental moderna","Victor Silhy","por el mined","El Salvador","$5.00",1,"$5.00"),
    ("500-004-004","Quimica Organica (segunda edicion)","Virgilio Gonzales","Practice-Hall. H","Mexico","$30.00",1,"$30.00"),
    ("500-006-007","Quimica 11ª","Lilia Gutierrez Rivera","Educar editores","Colombia","$25.00",2,"$50.00"),
    ("500-008-009","Investiguemos Quimica 10","Yeny Moncada","Voluntad S. A","Colombia","$15.00",2,"$30.00"),
    ("500-010-010","Quimica 10 (Nueva edicion)","Julia Cesar Paveda","Educar editores","Colombia","$10.00",1,"$10.00"),
    ("500-011-011","Quimica (plan basico)","Julio zuazo","Tipografia Ramirez","Sn Salvador","$7.00",1,"$7.00"),
    ("500-012-012","Quimica General I","Francisco M.","Derecho Reservado","El Salvador","$9.00",1,"$9.00"),
    ("500-013-013","Quimica General II (edicion actual)","Francisco M.","Derecho Reservado","El Salvador","$9.00",1,"$9.00"),
    ("500-014-014","Practica de Quimica","Maria del Consuelo","McGraw-Hill","Mexico","$12.00",1,"$12.00"),
    ("500-015-015","Quimica 2","Anibal Bascoñan","Limusa Noriega","Mexico","$18.00",1,"$18.00"),
    ("500-016-016","Maravillas de la Quimica","Martinez Cortez","EPSA","Mexico","$20.00",1,"$20.00"),
    ("500-017-018","Quimica y Biologia Molecular","L. A Lozano","McGraw-Hill","Madrid","$20.00",2,"$40.00"),
    ("500-019-020","Psicologia de la adolescencia 1ª año","Jorge A. Castrillo","Servicios educa","Sn Salvador","$8.00",2,"$16.00"),
    ("500-021-022","Psicologia de la adolescencia 2ª año","Jorge A. Castrillo","Servicios educa","Sn Salvador","$8.00",2,"$16.00"),
    ("500-023-024","Biologia 2","Hilda Victoria I.","Santillana 2000","Mexico","$15.00",2,"$30.00"),
    ("500-025-027","Investiguemos quimica II","Yeny Moncada","Voluntad S. A","Colombia","$15.00",3,"$45.00"),
    ("500-028-031","Guia metodorogica para la realizacion de seminarios sobre psicologia de la acb","Jose Meigar Brizu","oxelutian","Sn Salvador","$12.00",4,"$48.00"),
    ("500-032-033","Quimica Organica (nomenclatura)","Francisco Castillo","Derecho Reservado","Col.layco","$4.00",2,"$8.00"),
    ("500-034-037","Botanica","Fredrich Bay","Editex","España","$15.00",4,"$60.00"),
    ("500-038-038","Evolucion","Angelica Brocht","Editex","España","$15.00",1,"$15.00"),
    ("500-039-042","principios entregular de Zoologia","Hick Larson","Mc Graw- Hill","Madrid","$20.00",4,"$80.00"),
    ("500-043-044","Quimica Organica (formulas nomenclatura reacciones)","Francisco Castillo","Derecho Reservado","Col.layco","$6.00",2,"$12.00"),
    ("500-045-048","Practicas de Quimica 2","Samuel Arteaga","Santillana 2000","Mexico","$7.00",4,"$28.00"),
    ("500-049-049","Quimica 2","Rosa Maria Catala","Santillana 2000","Mexico","$19.00",1,"$19.00"),
    ("500-050-052","Practica de Quimica 3","Samuel Arteaga","Santillana 2000","Mexico","$7.00",3,"$21.00"),
    ("500-053-054","Biologia 2 XXI","Marta R. taticirte","McGraw-Hill","Madrid","$25.00",2,"$50.00"),
    ("500-055-055","El Salvador en imágenes","","Derecho Reservado","","$25.00",1,"$25.00"),
    ("500-056-057","Quimica Organica (quiesta edicion)","Philip S. Bailey","Pearson Educa","Mexico","$30.00",2,"$60.00"),
    ("500-058-058","Biologia Moderna","J. H otto A. towle","McGraw-Hill","Mexico","$15.00",1,"$15.00"),
    ("500-059-060","Biologia 8 edu.","Claude A. Vilee","McGraw-Hill","Mexico","$35.00",2,"$70.00"),
    ("500-061-061","biologia ( la vida y sus procesos)","Blanca Pilar","Publicaciones cultural","Mexico","$30.00",1,"$30.00"),
    ("500-062-063","Biologia Quinta Edicion","Salomon Berg.","Mc Graw- Hill","Mexico","$50.00",2,"$100.00"),
    ("500-064-065","Quimica 1","Monica P. Alegria","Santillana Polimeral","Argentina","$15.00",2,"$30.00"),
    ("500-066-066","Libro de los experimentos cientificos","Jane Bingham","Comen","Argentina","$8.00",1,"$8.00"),
    ("500-067-068","Biologia( la dinamica de la vida)","Alton Biggs","Mc Graw- Hill","Mexico","$50.00",2,"$100.00"),
    ("500-069-070","Antologia de la paz","Jose Maria Molina","Anafora Nova","España","$25.00",2,"$50.00"),
    ("500-071-071","Protagonistas de la Historia","Marisol Pales","Madrid","España","$50.00",1,"$50.00"),
    ("500-072-073","Educacion para la salud","Francisco Miglio","Santillana Secundaria","Argentina","$50.00",2,"$100.00"),
    ("500-074-075","Ciencia Naturales y Tecnologias 2","Francisco Cuniglio","Santillana Educaccion.","Argentina","$25.00",2,"$50.00"),
    ("500-076-077","Ciencias Naturales 1","Jorge Luis Galindo","Santillana Educacion.","El Salvador","$20.00",2,"$40.00"),
    ("500-078-078","La mujeres hablan del sexo","Pearlie Mcnell","SERRES","Barcelona","$3.00",1,"$3.00"),
    ("500-079-079","Ciencias Naturales 1º Año General","Luis H. Jovel","ESE. Ediciones","El Salvador","$20.00",1,"$20.00"),
    ("500-080-088","Ciencias Naturales Enciclopedia","Maria Margarita Gaston.","La Fer","Mexico","$25.00",8,"$200.00"),
    ("500-089-089","Ciencias Nturales 2º Año General","Luis H. Jovel","ESE. Ediciones","El Salvador","$20.00",1,"$20.00"),
    ("500-090-090","Medio Ambiente Sano","Joaquin Samayoa","Modulos de Educacion","El Salvador","$10.00",1,"$10.00"),
    ("500-100-100","Ciencias 7","Magaly Araceli Lopèz","Santillana","El Salvador","$15.00",1,"$15.00"),
    ("500-101-101","Fisica","Francisco Andia","Ceesa","Mexico","$35.00",1,"$35.00"),
    ("500-102-103","Fisica 2 Principios Y Problemas","Paul w. Zitze Witz","Mc Graw- Hill","Colombia","$25.00",2,"$50.00"),
    ("500-104-105","Maravillas de la Fisica 2","Martinez Cortez","Elsa","Mexico","$20.00",1,"$20.00"),
    ("500-106-107","Fisica II","Eduardo Godoy","Educar editores","Colombia","$20.00",2,"$40.00"),
    ("500-108-109","Fisica Fundamental 2","Michel Valero","Grupo Norma","Colombia","$15.00",2,"$30.00"),
    ("500-110-110","Fisica II Santillana","Mauricio Bullen","Santillana","Colombia","$12.00",1,"$12.00"),
    ("500-111-111","Fundamentos  de Fisica Tomo 1","Joseph H. Kepes","Mc Graw- Hill","Mexico","$12.00",1,"$12.00"),
    ("500-112-112","El cuerpo Humano","Eva Maria Gerst","Editex","España","$15.00",1,"$15.00"),
    ("500-113-113","Fisica Tercera Edicion","Douglas Glancoli","Phh Prentice Hall","Mexico","$30.00",1,"$30.00"),
    ("500-114-118","Practicas de Laboratorio  de Fisica","Gregorio Morones","HARLA","Mexico","$9.00",5,"$45.00"),
    ("500-119-119","Genetica de las poblaciones y evolucion","Thomas G. Gregg","UNIONTIPOGRAFICA","Mexico","$5.00",1,"$5.00"),
    ("500-120-121","Investiguemos 10 fisicas","Mauricio Villegas","Voluntad S. A","Colombia","$12.00",2,"$24.00"),
    ("500-122-122","La Magia de la Fisica","Rosalia Allier","Epsa","Mexico","$10.00",1,"$10.00"),
    ("500-123-123","Fundamentos de fisica tomo II","Frederick Bouche","Mc Graw- Hill","Mexico","$15.00",1,"$15.00"),
    ("500-124-124","Fisica Principios y Problemas","Paul w. Zitze Witz","Mc Graw- Hill","Colombia","$25.00",1,"$25.00"),
    ("500-125-128","Introduccion a las fisica y a la quimica","Ana Isabel Leon","Santillana zooo","Mexico","$20.00",4,"$80.00"),
    ("500-129-129","Fisica 2 tercera edicion","Antonio Ribeiro","Uxroford","Mexico","$15.00",1,"$15.00"),
    ("500-130-130","Fisica aplicadas a las ciencias de salud","G.K Stro ther","Mc Graw- Hill","Mexico","$15.00",1,"$15.00"),
    ("500-131-131","Fisica Basica tippens","Poule.Fippenes","McGraw-Hill","Mexico","$15.00",1,"$15.00"),
    ("500-132-134","Guia didactica  III El medio ambiente y la comunidad","Jaime Roberto Lofec","Mined, El Salvador","El Salvador","$25.00",3,"$75.00"),
    ("500-135-136","Fisica quinta edicion","Serway Faughhn","Prentire hall","Mexico","$30.00",2,"$60.00"),
    ("500-137-137","Maravillas de la fisica I","Martinez Cortez","Epsa","Mexico","$12.00",1,"$12.00"),
    ("500-138-138","Ciencias 8º grado","Magaly Arrecis","Santillana","El Salvador","$12.00",1,"$12.00"),
    ("500-139-139","Fisica 10","Eduardo Zalamea","Educar editores","Colombia","$12.00",1,"$12.00"),
    ("500-140-141","Fisica I Segundo Grado","Antonio Ribeiro","oxford","Mexico","$15.00",2,"$30.00"),
    ("500-142-142","Fisica de juegos","Baver Gardner","UTEHA","Mexico","$9.00",1,"$9.00"),
    ("500-143-143","Fisica I Tippens","Paule tippens","Mc Graw- Hill","Bogota","$15.00",1,"$15.00"),
    ("500-144-145","para salvar la tierra el desafio ecologico","Ezequiel Ander","LUMEN","Argentina","$5.00",2,"$10.00"),
    ("500-146-147","Ecologia y Formacion Ambiental","Guadalupe Marquez","Mc Graw- Hill","Mexico","$10.00",2,"$20.00"),
    ("500-148-148","Fisica con experimentos sencillos G.ral","Antonio Maximo","OXOFORD","Mexico","$25.00",1,"$25.00"),
    ("500-149-149","Romero \"Cese la represion\"","Miguel Cavada","Editorial Maiz","El Salvador","$6.00",1,"$6.00"),
    ("500-150-151","Enciclopedia viscosa los seres vivos","Brian willians","Editorial Euerest","Madrid","$30.00",2,"$60.00"),
    ("500-152-153","paises del mundo","Brian willians","Editorial Euerest","Madrid","$30.00",2,"$60.00"),
    ("500-154-155","ciencia y tecnologia","Brian willians","Editorial Euerest","Madrid","$30.00",2,"$60.00"),
    ("500-156-156","Practica de laboratorido de Fisica","Morones","Harca","Mexico","$4.00",1,"$4.00"),
    ("500-157-157","Notas sobre el cielo y la Historia de la Naturalkeza","Albert Muyshondt","","El Salvador","$7.00",1,"$7.00"),
    ("500-158-158","Fisica General con Experimentos Sencillo","Beatriz Alvarenga","Harla","Mexico","$6.00",1,"$1.00"),
    ("500-159-159","Genetica","Willian D. Stansficld","Mc Graw- Hill","Mexico","$7.00",1,"$7.00"),
    ("500-160-160","Fisica General con Experimentos Sencillo","Beatriz Alvarenga","OXOFORD","Mexico","$7.00",1,"$7.00"),
    ("500-161-161","ciencia de la salud","Higashida","Mc Graw- Hill","Mexico","$6.00",1,"$6.00"),
    ("500-162-163","Bioquimica y fundamentos de Quimica Organica","Herbert Betan Court","Direccion de Publicaciones","El Salvador","$5.00",2,"$10.00"),
    ("500-164-165","Fundamentos de la Quimica II","Mario a. Santos","","El Salvador","$5.00",2,"$10.00"),
    ("500-166-166","Procedimientos de la basura urbana","Rodolfo Trejo Vazquez","Trillas","Mexico","$4.00",1,"$4.00"),
    ("500-167-167","La evolucion del ser humano","Grovani Crrada","EDITEX","España","$4.00",1,"$4.00"),
    ("500-168-169","Historia del mundo","Brian willians","Editorial Euerest","Madrid","$30.00",2,"$60.00"),
    ("500-170-170","Ecologia para niños y niñas","Janice Vancleare","Limusa","El Salvador","$6.00",1,"$6.00"),
    ("500-171-171","Ecologia","Jose Innacio Martinez","UCA Esitores","El Salvador","$3.00",1,"$3.00"),
    ("500-172-172","Vida real de la Quimica","Ministerio de Educacion","TSD-EXEX","El Salvador","$2.00",1,"$2.00"),
    ("500-173-174","Importancia de la quimica","Ministerio de Educacion","TSD-EXEX","El Salvador","$2.00",2,"$4.00"),
    ("500-175-175","Quimica","Julio Cesar Poveda","Uducar Editores","El Salvador","$3.00",1,"$3.00"),
    ("500-176-177","El universo","Brian willians","Editorial Euerest","Madrid","$30.00",2,"$60.00"),
    ("500-178-179","Investigacion II Fisica","Ricardo Ramirez","Voluntad S. A","Colombia","$6.00",2,"$12.00"),
    ("500-180-181","El planeta tierra","Brian willians","Editorial Euerest","Madrid","$30.00",2,"$60.00"),
    ("500-182-183","Atlas del mundo","Dr.E.C Barret","Viceros Vives","Alemania","$35.00",2,"$70.00"),
    ("500-184-185","Plantas Silvestres Comestibles","Dogmar Lanska","SUSAETA","España","$4.00",2,"$8.00"),
    ("500-186-186","Trigonometria","Teresa Rojano","IBEOAMERICA","Mexico","$5.00",1,"$5.00"),
    ("500-187-187","Algebra Elemental","Barnett  Rich","Mc Graw- Hill","Mexico","$5.00",1,"$5.00"),
    ("500-188-191","Teoria del Numero","Rodolfo Morales","Direccion de Publicaciones","El Salvador","$3.00",4,"$12.00"),
    ("500-192-192","Matematica Basica Preuniversitaria","Willian Mendoza","UCA Esitores","El Salvador","$7.00",1,"$7.00"),
    ("500-193-194","Calculo diferencial e integral","Arquimides Caballe","ESFINGE","Mexico","$7.00",2,"$14.00"),
    ("500-195-195","Matematica Previas al calculo","Louis Leithold","Castillo","U.S.A","$15.00",1,"$15.00"),
    ("500-196-197","Saber matematico es resolver problemas","Eduardo Mancera","IBEOAMERICA","Mexico","$7.00",2,"$14.00"),
    ("500-198-199","Como hacer un gran estudiante de matematicas","Richard Smith","Thomson","U.S.A","$10.00",2,"$20.00"),
    ("500-200-201","Festival Matematico","Espuranza Casas","Editorial Magisterio","Colombia","$5.00",2,"$10.00"),
    ("500-202-203","Juegos Matematicos","Esperanza Casas","Editorial Magisterio","Colombia","$5.00",2,"$10.00"),
    ("500-204-205","Divertidas Matematicas","Esperanza Casas","Editorial Magisterio","Colombia","$5.00",2,"$10.00"),
    ("500-206-207","Diccionario y manual de Matematicas","Eugene D. Nicbds","IBEOAMERICA","Mecico","$9.00",2,"$18.00"),
    ("500-208-209","Matematica I","Jose Coera","ANAYA","España","$12.00",2,"$24.00"),
    ("500-210-211","Fundamentos de la matematica","Silvia Lazo","LIMUSA","Mexico","$15.00",2,"$30.00"),
    ("500-212-213","Matematica/polimonial Funciones I","Silvia V. Altrran","Loogseller","Agentina","$10.00",2,"$20.00"),
    ("500-214-215","Funciones","Fernando Alvarez","Viceros Vives","España","$7.00",2,"$14.00"),
    ("500-216-217","Funciones Matematicas","Fernando Alvarez","Viceros Vives","España","$7.00",2,"$14.00"),
    ("500-218-219","Matematica , Bliomodal, Funciones II","Silvia Altrran","Longseller","Argentina","$10.00",2,"$20.00"),
    ("500-220-221","Matematica , Bolimodal Funciones I","Silvia Altrran","Longseller","Argentina","$10.00",2,"$20.00"),
    ("500-222-222","Funciones y relaciones","Luz de Maria Rangel","Trillas","Mexico","$12.00",1,"$12.00"),
    ("500-223-224","Funciones y graficas","Carmen Azcarate","SINTESIS","Madrid","$10.00",2,"$20.00"),
    ("500-225-226","Las funciones matematicas elementales","Ramon Mendoza","Trillas","España","$15.00",2,"$30.00"),
    ("500-227-228","Fractal I","Fernando Alvarez","Viceros Vives","España","$15.00",2,"$30.00"),
    ("500-229-230","Fractal II","Fernando Alvarez","Viceros Vives","España","$15.00",2,"$30.00"),
    ("500-231-232","Fractal III","Fernando Alvarez","Viceros Vives","España","$15.00",2,"$30.00"),
    ("500-233-234","Fractal IV","Fernando Alvarez","Viceros Vives","España","$15.00",2,"$30.00"),
    ("500-235-236","Nuevo Alfa 10","Vladimir Moreno","Ediciones Norma","Colombia","$20.00",2,"$40.00"),
    ("500-237-238","Nuevo Alfa 11","Vladimir Moreno","Ediciones Norma","Colombia","$20.00",2,"$40.00"),
    ("500-239-239","Matematica Previas al calculo","Louis Leithold","OXOFORD","Mexico","$25.00",1,"$25.00"),
    ("500-240-240","Precalculo","Raymond A. Barnet","LIMUSA","Mexico","$30.00",1,"$30.00"),
    ("500-241-242","Calculo","Roberet I. Smith","Mc Graw- Hill","Mecico","$35.00",2,"$70.00"),
    ("500-243-244","Probabilidad y estadistica","Samuel Fuenlabreca","Mc Graw- Hill","Mexico","$15.00",2,"$30.00"),
    ("500-245-245","Algebra Superios","Murray R. Spieget","Mc Graw- Hill","Mexico","$20.00",1,"$20.00"),
    ("500-246-246","Algebra","Raymond A. Barnet","Mc Graw- Hill","Mexico","$20.00",1,"$20.00"),
    ("500-247-248","Algebra con aplicaciones","Thomas Butts","OXOFORD","Mexico","$30.00",2,"$60.00"),
    ("500-249-250","Calculo","Larson","Mc Graw- Hill","Mexico","$25.00",2,"$50.00"),
    ("500-251-251","Elementos de probabilidad y estadistica","Alberto Moreno","Alfaomega","Mexico","$15.00",1,"$15.00"),
    ("500-252-253","Introduccion a la estadistica y sus aplicación","R. Cao Abad","Piramides","Madrid","$30.00",2,"$60.00"),
    ("500-254-254","Estadistica II","Gildaberto Bonilla","UCA Esitores","El Salvador","$15.00",1,"$15.00"),
    ("500-255-255","Estadistica Basica","Guillermo Pastor","Trillas","Mexico","$20.00",1,"$20.00"),
    ("500-256-257","Estadistica I","Raul Aguilera","UCA Esitores","El Salvador","$10.00",2,"$20.00"),
    ("500-258-258","Estadistica II","John. E. Trevnd","Prentire hall","Mexico","$20.00",1,"$20.00"),
    ("500-259-259","Estadistica Elemental","John. E. Trevnd","Prentire hall","Mexico","$20.00",1,"$20.00"),
    ("500-260-263","Estadistica Problemas Resueltos","Maria Josefa Peralta","Piramides","Madrid","$25.00",4,"$100.00"),
    ("500-264-267","Introduccion a la estadistica","Lincoln L. Chao","Secsa","Mexico","$25.00",4,"$100.00"),
    ("500-268-269","Metodos estadisticos","Said Infantel Gil","Trillas","Mexico","$30.00",2,"$60.00"),
    ("500-270-271","Azar y Probabilidad","Juan Diaz Gondino","SINTESIS","España","$5.00",2,"$10.00"),
    ("500-272-272","Mecanica para ingenieron: Estadistica","Ferdinand L. Singa","HARLA","MeXico","$8.00",1,"$8.00"),
    ("500-273-273","Costos III","Cristobal de Rio Gonzalez","ECAESA","","$6.00",1,"$6.00"),
    ("500-274-275","Educacion Estetica III","Luis Melgar","OXCELATLAN","El Salvador","$3.00",2,"$6.00"),
    ("500-276-276","Estadistica Basica","Guillermo Pastor","Trillas","Mecico","$20.00",1,"$20.00"),
    ("500-277-278","Algebra Aplicada","Murphy Jonson","Trillas","Mecico","$25.00",2,"$50.00"),
    ("500-279-280","Algrebra: Trigonometria y geometrial analitica","Stanley A. Smith","Addison Wesley","Mexico","$30.00",2,"$60.00"),
    ("500-281-282","Algebra","Stanley A. Smith","Addison Wesley","Mexico","$30.00",2,"$60.00"),
    ("500-283-284","Algebra","Barnett Zieraler","Mc Graw- Hill","Mexico","$35.00",2,"$70.00"),
    ("500-285-286","Aritmetica","Auxelio Baldor","Publicaciones cultural","Mecico","$35.00",2,"$70.00"),
    ("500-287-287","Contabilidad financier","Gerardo Guardado","Mc Graw- Hill","Mecico","$15.00",1,"$15.00"),
    ("500-288-288","Analisis Finaciero","James O Gill","IBEOAMERICA","Colombia","$4.00",1,"$4.00"),
    ("500-289-290","Contabilidad Bancaria","Manuel de Jesus Gomez","Ediciones Conto","El Salvador","$4.00",2,"$8.00"),
    ("500-291-291","Contabilidad de sociedad","Maria Elena Morales","Mc Graw- Hill","Mexico","$8.00",1,"$8.00"),
    ("500-292-292","Norma de contabilidad financiera","Francisco Morales","CCS","El Salvador","$4.00",1,"$4.00"),
    ("500-293-294","Algebra y trigonometria","Raymond A. Barnet","Mc Graw- Hill","Mexico","$25.00",2,"$50.00"),
    ("500-295-295","Diccionario para contadores","Eric L. Khler","UTEHA","Mexico","$15.00",1,"$15.00"),
    ("500-296-296","Contabilidad Comercial","Jose Prospero","OXCELOTLAN","El Salvador","$15.00",1,"$15.00"),
    ("500-297-297","Contabilidad Financiera","Gerardo Guajado","Mc Graw- Hill","Mexico","$10.00",1,"$10.00"),
    ("500-298-298","Trigonometria","Teresa Rojano","IBEOAMERICA","Mexico","$15.00",1,"$15.00"),
    ("500-299-300","Geometria Descriptiva","Katbryn Halliday","Thomson","España","$20.00",2,"$40.00"),
    ("500-301-302","Geometria","Eugenio Fillar","IBEOAMERICA","Mecico","$20.00",2,"$40.00"),
    ("500-303-303","Geometria y trigonometria","J. A. Baldor","Publicaciones cultural","Mecico","$40.00",1,"$40.00"),
    ("500-304-305","Geometria","Stanley  Clemons","Addison Wesley","Mexico","$40.00",2,"$80.00"),
    ("500-306-307","Geometria Analitica","Carlos Torres","Santillana","El Salvador","$20.00",2,"$40.00"),
    ("500-308-308","Matematica Progresiva","Nelson","Ediciones Norma","Colombia","$15.00",1,"$15.00"),
    ("500-309-309","Investigacion de Mercados","Laura Fischer","Mc Graw- Hill","Mexico","$10.00",1,"$10.00"),
    ("500-310-310","Contabilidad Comercial","Jose Prospero","OXCELOTLAN","El Salvador","$5.00",1,"$5.00"),
    ("500-311-311","Matematica Financiera","Jose Villeda","UCA Esitores","El Salvador","$10.00",1,"$10.00"),
    ("500-312-313","Algebra y trigonometria","Murphy Jonson","Trillas","Mexico","$20.00",2,"$40.00"),
    ("500-314-316","Estadistica Simplificada","Luis Catillo","Trillas","Mexico","$15.00",3,"$45.00"),
    ("500-317-318","Estadistica paso a paso","Howaro B.","Trillas","Mexico","$25.00",2,"$50.00"),
    ("500-319-322","Estadistica I Probabilidad","Raul Aguilera","UCA Esitores","El Salvador","$30.00",4,"$120.00"),
    ("500-323-323","Probabilidad y estadistica","Arturo Arango","Mc Graw- Hill","Mexico","$20.00",1,"$20.00"),
    ("500-324-325","Estadistica II","Raul Aguilera","UCA Esitores","El Salvador","$24.00",2,"$48.00"),
    ("500-326-326","Algebra y trigonometria","Lewis Hicsch","Prentire hall","Mexico","$30.00",1,"$30.00"),
    ("500-327-327","Estadistica II","Gildaberto Bonilla","UCA Esitores","El Salvador","$10.00",1,"$10.00"),
    ("500-328-328","Estadistica Comercial","Siro Martinez","Norma","Colombia","$20.00",1,"$20.00"),
    ("500-329-330","Aritmetica y Algebra","Samuel Fucis","Mc Graw- Hill","Mexico","$25.00",2,"$50.00"),
    ("500-331-331","Estadistica Elemental","Johnn E. Freund","Prentire hall","Mexico","$25.00",1,"$25.00"),
    ("500-332-333","Super Matematicas","ArdilaGutienez","Voluntad S. A","Colombia","$10.00",2,"$20.00"),
    ("500-334-335","Nova 10 Matematica","Victor Hernando","Voluntad S. A","Colombia","$10.00",2,"$20.00"),
    ("500-336-336","Elementos de matematica","Maria de la Paz","Santillana","El Salvador","$4.00",1,"$4.00"),
    ("500-337-338","Matematicas 3 Geometria y trigonometria","Francisco Jose Ortriz","Publicaciones cultural","Mexico","$5.00",2,"$10.00"),
    ("500-339-341","Matematica comun 3º año","","Editorial Publitex","El Salvador","$4.00",3,"$12.00"),
    ("500-342-343","Matematicas 3 para ciencias economicas","Raul Aguilera Liborio","UCA Esitores","El Salvador","$5.00",2,"$10.00"),
    ("500-344-344","Matematica practica","Alfredo Olmos","Voluntad S. A","Colombia","$7.00",1,"$7.00"),
    ("500-345-345","Elementos de matematicas pre-universitaria","Willian Mendoza","UCA Esitores","El Salvador","$7.00",1,"$7.00"),
    ("500-346-346","Matematica vocacional","Peter Moms Staples","Editorial Publitex","El Salvador","$5.00",1,"$5.00"),
    ("500-347-347","Matematica 2 algebra y trigonometria","Ortriz Campos","Publicaciones cultural","Mexico","$5.00",1,"$5.00"),
    ("500-348-349","Matematica 2 para ciencias economicas","Raul Aguilera","UCA Esitores","El Salvador","$5.00",2,"$10.00"),
    ("500-350-352","Matematica 2 guis del maestros","Dr. Jose H. Diaz","Cultura Ediciones","Madrid","$5.00",3,"$15.00"),
    ("500-353-354","Matematica contemporanea","Jack R. Britton","OXFORD","Mexico","$8.00",2,"$16.00"),
    ("500-355-356","Matematica 2º año de Bachillerato","Luis Maria Ormachea","ESE. Ediciones","El Salvador","$7.00",2,"$14.00"),
    ("500-357-358","Orbita Matematica Ciencia de la Naturaleza","Nilo Carlos Bobillo","Santillana","El Salvador","$10.00",2,"$20.00"),
    ("500-359-360","Orbita Matematica Ciencia Sociales","Pedro Jimenez Lopez","Santillana","El Salvador","$10.00",2,"$20.00"),
    ("500-361-362","Matematico y para ciencias economicas","Raul Aguilera Liborio","UCA Esitores","El Salvador","$9.00",2,"$18.00"),
    ("500-363-365","Matematica preescolar guia para el maestro","Dr. Jose H. Diaz","Cultura Ediciones","Madrid","$7.00",3,"$21.00"),
    ("500-366-369","Matematica I","Robledo Vazquez","Trillas","Mexico","$10.00",4,"$40.00"),
    ("500-370-371","Limites matematicos I","Fernando Alvarez","Vicens vives","España","$10.00",2,"$20.00"),
    ("500-372-372","Mtematica I","Pablo J. Kaczor","Santillana","El Salvador","$10.00",1,"$10.00"),
    ("500-373-374","Matematica 1º Bachillerato","Andres Nortes","Santillana","El Salvador","$10.00",2,"$20.00"),
    ("500-375-376","Matematica 1º Bacjillerato","Manolo Guardado","ESE. Ediciones","El Salvador","$8.00",2,"$16.00"),
    ("500-377-377","Matematica primer año","Lic. Raul Agulera Liborio","UCA Esitores","El Salvador","$8.00",1,"$8.00"),
    ("500-378-378","Matematica 1º Bachillerato","Lic. Raul Agulera Liborio","UCA Esitores","El Salvador","$10.00",1,"$10.00"),
    ("500-379-379","Matematica 2º año de Bachillerato","Lic. Raul Agulera Liborio","UCA Esitores","El Salvador","$10.00",1,"$10.00"),
    ("500-380-388","Matematica I 1º año","Lic. Raul Agulera Liborio","UCA Esitores","El Salvador","$9.00",9,"$81.00"),
    ("500-389-391","Teoria del numero","Rodolfo Morales","Direcciones de publicacion","El Salvador","$7.00",3,"$21.00"),
    ("500-392-394","Guia metodologica para matematica","Teresa Angeles Sandoval","Ministerio de Educacion","El Salvador","$7.00",3,"$21.00"),
    ("500-395-396","Matematicas 8º grado","Delfilia Magali Pazzetty","Santillana","El Salvador","$6.00",2,"$12.00"),
    ("500-397-397","Matematica Progresiva","Nelson Condoño","Editorial Norma","Colombia","$7.00",1,"$7.00"),
    ("500-398-398","Administracion total de calidad","Joann B. Haberer","IBEOAMERICA","Mexico","$7.00",1,"$7.00"),
    ("500-399-399","Tecnologia de servicios","Javier Cerna","Paraninfo","Madrid","$8.00",1,"$8.00"),
    ("500-400-404","Matematica 9º grado","Jose Raymundo Lara","Editorial Lara Velasquez","El Salvador","$5.00",5,"$25.00"),
    ("500-405-408","Matematica 8º grado","Jose Raymundo Lara","Editorial Lara Velasquez","El Salvador","$5.00",4,"$20.00"),
    ("500-409-409","Matematica 3º año Bachillerato","Jose Raymundo Lara","Editorial Lara Velasquez","El Salvador","$5.00",1,"$5.00"),
    ("500-410-417","Matematica 2º año de Bachillerato","Jose Raymundo Lara","Editorial Lara Velasquez","El Salvador","$5.00",8,"$40.00"),
    ("500-418-424","Matematica 2º año","Jose Raymundo Lara","Editorial Lara Velasquez","El Salvador","$5.00",7,"$35.00"),
    ("500-425-426","Matematica 3º año","Jose Raymundo Lara","Editorial Lara Velasquez","El Salvador","$5.00",2,"$10.00"),
    ("500-427-431","Matematica 1º año","Jose Raymundo Lara","Editorial Lara Velasquez","El Salvador","$5.00",5,"$25.00"),
    ("500-432-438","Matematica 1º año","Jose Raymundo Lara","Editorial Lara Velasquez","El Salvador","$5.00",7,"$35.00"),
    ("500-439-489","Matematica 10/ 1º Año de Bachillerato","Ministerio de Educacion","Quebecer World Bogota","Bogota","$10.00",51,"$510.00"),
    ("500-490-490","Tablas Matematicas","Allen Baldor","Ediciones Mejora","Nueva York","$4.00",1,"$4.00"),
    ("500-491-491","Presupuesto","Cristobal de Rio Gonzalez","ECAESA","Mexico","$5.00",1,"$5.00"),
    ("500-492-493","Como comprendemos los estados financieros","James O Gill","SECAP","","$4.00",2,"$8.00"),
    ("500-494-494","Ciencias Naturales de 1 año de Bachillerato","Rosa Margarita Montalbo","Santillana","El Salvador","$10.00",1,"$10.00"),
    ("500-495-496","Paisajes","Ramon de Jesus Rodriguez","Parramon","España","$7.00",2,"$14.00"),
    ("500-497-497","Guia de Educacion","Ministerio de Educacion","MINED","El Salvador","$5.00",1,"$5.00"),
    ("500-498-499","Estampado con plantas","Heidrum Dufther","Ediciones Ceac","España","$8.00",2,"$16.00"),
    ("500-500-500","Modelo de prevencion de desastres","Ministerio de Educacion","MINED","El Salvador","$5.00",1,"$5.00"),
    ("500-501-501","Historia Natural","Ministerio de El Salavador","MINED El Salvador","El Salvador","$6.00",1,"$6.00"),
    ("500502-502","Contabilidad FinancierA III","Msc. Jose Noel Argueta Iglesias","UCA Esitores","El Salvador","$15.00",1,"$15.00"),
    ("500503-503","Contabilidad de Costo I   2° Edicion","Msc. Jose Noel Argueta Iglesias","UCA Esitores","El Salvador","$20.00",1,"$20.00"),
    ("500504-504","Matematica I 1º año, Sugerencia Metologica Tomo I ESMATE","Francisco Mejia y equipo tecnico","MINED El Salvador","El Salvador","$25.00",1,"$25.00"),
    ("500505-505","Matematica I 1° año, sugerencia Metologica Tomo II ESMATE","Francisco Mejia y equipo tecnico","MINED El Salvador","El Salvador","$25.00",1,"$25.00"),
    ("500506-506","Matemática II 2° año, sugerencia Metodologica Tomo I ESMATE","Francisco Mejia y equipo tecnico","MINED El Salvador","El Salvador","$25.00",1,"$25.00"),
    ("500507-507","Matematica II  2° año, sugerencia Metodologica Tomo II ESMATE","Francisco Mejia y equipo tecnico","MINED El Salvador","El Salvador","$25.00",1,"$25.00"),
    ("600-001-001","Contabilidad de sociedad","Joaquin Moreno","Instituto Mexicano de Contadores Publicos","Mexico","$15.00",1,"$15.00"),
    ("600-002-002","Paso a paso en administracion","Cecilia Gallar","Ministerio de Educacion","El Salvador","$5.00",1,"$5.00"),
    ("600-003-003","lineamientos para el comercio","","Ministerio de Educacion","El Salvador","$6.00",1,"$6.00"),
    ("600-004-006","Escuela para padres y madres","","Ministerio de Educacion","El Salvador","$6.00",3,"$18.00"),
    ("600-007-009","Contabilidad Financiera","Jose Prospero Arias","OXCELOTLAN","El Salvador","$5.00",3,"$15.00"),
    ("600-010-010","Ley del Menor Infractor","","Equipo Maiz","El Salvador","$4.00",1,"$4.00"),
    ("600-011-011","El arbitraje Comercial","Humberto Briseño","Limusa","Mexico","$5.00",1,"$5.00"),
    ("600-012-012","Administracion Financiera Bancaria","Lawrence J. Gitman","Karla","Mexico","$10.00",1,"$10.00"),
    ("600-014-014","Contabilidad de Comercio","Reyes Perez","Limusa","Mexico","$6.00",1,"$6.00"),
    ("600-015-015","Topografia","Montes de Oca","","Mexico","$5.00",1,"$5.00"),
    ("600-016-016","Tipografia Gregg","John Robert Gregg","Mc Graw- Hill","Mexico","$5.00",1,"$5.00"),
    ("600-017-017","Principios de Administracion","George R. Terry","Editorial Continental","España","$10.00",1,"$10.00"),
    ("600-018-180","Administracion de Empresa","Jose Melgar","OXCELOTLAN","El Salvador","$10.00",1,"$10.00"),
    ("600-019-021","Administracion de Empresa","Agustin Reyes","Limusa","Mexico","$5.00",3,"$15.00"),
    ("600-022-022","Catalago Academico","Universidad de El Salvador","","El Salvador","$5.00",1,"$5.00"),
    ("600-023-023","Sistema de Ahorro para pensiones","Super Intendencia de Pensiones","","El Salvador","$5.00",1,"$5.00"),
    ("600-024-024","Taquigrafia Gregg","Felix Arce Lugo","Mc Graw- Hill","Mexico","$4.00",1,"$4.00"),
    ("600-025-025","Ejercicios progresivos de taquigrafia","Johh Robert Gregg","Mc Graw- Hill","Mexico","$4.00",1,"$4.00"),
    ("600-026-026","Curso de taquigrafia Gregg","Johh Robert Gregg","Mc Graw- Hill","Mexico","$4.00",1,"$4.00"),
    ("600-027-027","Auxiliar de taquigrafia","Felix Arce Lugo","Mc Graw- Hill","Mexico","$3.00",1,"$3.00"),
    ("600-028-029","Taquigrafia pitman oro","Jhalia Dominguez","Mc Graw- Hill","Mecico","$4.00",2,"$8.00"),
    ("600-030-031","Redaccion comercial y estructurada","Rojas","Mc Graw- Hill","Mexico","$5.00",2,"$10.00"),
    ("600-032-032","Elaboración de efectivo","Jose Noel Argueta","Imprenta Universitaria","El Salvador","$9.00",1,"$9.00"),
    ("600-033-033","Todo sobre titulo valores","Luis Vasquez Lopez","Editorial Lis","El Salvador","$7.00",1,"$7.00"),
    ("600-034-034","Introduccion al derecho mercantil","Alejandro Ramirez Valenzuela","Limusa","Mexico","$7.00",1,"$7.00"),
    ("600-035-035","Ley del impuesto transferido","Ricardo Mendoza Orantes","Editorial Juridica Salvadoreña","El Salvador","$5.00",1,"$5.00"),
    ("700-001-002","Ajedrez","Franc Oyepa","LALISA","España","$10.00",2,"$20.00"),
    ("700-003-004","Como dibujar Comicos","Martinez Roca","MARBOCKS","España","$10.00",2,"$20.00"),
    ("700-005-006","Comics para principiantes","Martinez Roca","MARBOCKS","España","$10.00",2,"$20.00"),
    ("700-007-007","Curso Basico de dibujo","Arnesto Payes","Publigrafic","El Salvador","$5.00",1,"$5.00"),
    ("700-008-009","Tenis Arebicos","Bill Wright","Trillas","Mexico","$5.00",2,"$10.00"),
    ("700-010-011","1000 ejercicios y juegos de gimnasia ritmica","Anna Barta Perogot","PADOTRIBO","Barcelona","$10.00",2,"$20.00"),
    ("700-012-013","Ejercicios desaconsejantes en la actividad fisica","Pedro Angel Lopez","INDES","Barcelona","$5.00",2,"$10.00"),
    ("700-014-015","Teatro","Luis Mario Moncoa","Santillana","El Salvador","$5.00",2,"$10.00"),
    ("700-016-017","Educacion Estetica","Luis Melgar","OXCELOTLAN","El Salvador","$4.00",2,"$8.00"),
    ("700-018-018","Educacion estetica I","Luis Melgar","OXCELOTLAN","El Salvador","$3.00",1,"$3.00"),
    ("700-019-019","Lenguaje de Arquitectura","Goffrey Droadbent","Limusa","Mexico","$7.00",1,"$7.00"),
    ("700-020-020","Tecnica y modelos","Wilma Strabello Bellimi","Susaeta","España","$6.00",1,"$6.00"),
    ("700-021-021","Figuras de pan","Teresa Goizueta","Susaeta","España","$7.00",1,"$7.00"),
    ("700-022-022","Hacer y decorar velaz","Wilma Strabello Bellimi","Susaeta","España","$5.00",1,"$5.00"),
    ("700-023-024","Haz tus propias mascaras","Claude Fromenty","Susaeta","España","$8.00",2,"$16.00"),
    ("700-025-026","Decorar","Cristina Sparandec","Susaeta","España","$6.00",2,"$12.00"),
    ("700-027-027","Espuma recortable","Lurence Wichegrond","Susaeta","España","$7.00",1,"$7.00"),
    ("700-028-029","Los secretos de pasta","Pascale Etcheverry","Susaeta","España","$5.00",2,"$10.00"),
    ("700-030-030","El arte de crear muñecas","Teresa Goizueta","Susaeta","España","$6.00",1,"$6.00"),
    ("800-001-002","Muralla china","Franz Kafka","edicomunicacion","España","$3.00",2,"$6.00"),
    ("800-003-005","El viejo y el mar","Ernest Heminway","educa","Costa Rica","$2.00",3,"$6.00"),
    ("800-006-007","Frankentein","Mary w. Shelley","sm","España","$5.00",2,"$10.00"),
    ("800-010-013","El principito","Aintoine de Saint","educa","España","$2.00",4,"$8.00"),
    ("800-014-016","Los de abajo","Mariano Azuela","clasicas de oro","El Salvador","$2.00",3,"$6.00"),
    ("800-017-017","La ultima guinda","Jose Rutilio Quezada","roxsil","_","$4.00",1,"$4.00"),
    ("800-018-019","Huasipungo","Jorge Icaza","uca","El salvador","$3.00",2,"$6.00"),
    ("800-020-024","Puta vieja","Nieliton Barra","istmo","El Salvador","$3.00",5,"$15.00"),
    ("800-025-026","20 Cartas","Yolanda C. Mart","ROXSIL","_","$2.00",2,"$4.00"),
    ("800-027-028","Enieda","Pablo Virgilio","INTEGRO","España","$5.00",2,"$10.00"),
    ("800-029-030","El matadero","Esteban Echeverria","CANOA","El salvador","$2.00",2,"$4.00"),
    ("800-031-034","Antologia","Ruben Dario","EDUCA","El salvador","$3.00",4,"$12.00"),
    ("800-035-036","El ojos de la mujer","Gioconda Belli","ANAMA","Nicaragua","$4.00",2,"$8.00"),
    ("800-037-039","Don segunda sombra","Ricaldo Guiraldez","INTEGRA","España","$2.00",3,"$6.00"),
    ("800-040-040","La iliada","Homero","RIALP","Madrid","$5.00",1,"$5.00"),
    ("800-041-045","Electra","Sofocles","Alba","España","$3.00",5,"$15.00"),
    ("800-046-049","La metarmofosis","Ovidio","edicomunicacion","España","$4.00",4,"$16.00"),
    ("800-050-053","Tia tula","Miguel de una muno","Carlos A.longhur","España","$3.00",5,"$15.00"),
    ("800-054-055","Platero y Yo","Juan Ramon Jimenez","univercitario centro americano","Costa Rica","$4.00",2,"$8.00"),
    ("800-056-057","Romeo y Julieta","william shakespeare","alba","España","$4.00",2,"$8.00"),
    ("800-058-059","El vergonzoso  en el palacio","Tieso de Molina","edicomunicacion","España","$3.00",2,"$6.00"),
    ("800-060-071","Buscon","Francisco de Quevedo","mexicanos unidos","Mexico","$4.00",12,"$48.00"),
    ("800-072-075","Robinson Crusoe","Daniel de Foe","colección fontana","España","$4.00",4,"$16.00"),
    ("800-076-080","Fuenteovejuna","Lopez de Vega","mexicanos unidos","Mexico","$3.00",5,"$15.00"),
    ("800-081-089","Doña Barbara","Romulo Gallegos","","El Salvador","$4.00",8,"$32.00"),
    ("800-090-099","popol vuh","Jose Roberto Cea","canoa editores","El Salvador","$3.00",9,"$27.00"),
    ("800-100-104","señor gobernador","Hugo Lindo","concultura","El Salvador","$5.00",5,"$25.00"),
    ("800-105-107","Ollantay","_","publicaciones L","El Salvador","$3.00",3,"$9.00"),
    ("800-108-112","Nibelungos","Jose Roberto C.","CANOA","El Salvador","$4.00",5,"$20.00"),
    ("800-113-119","Bodas de sangre","Fedrico Garcia L","mexicanos unidos","Mexico","$3.00",7,"$21.00"),
    ("800-120-123","La ventana en el rostro","Roque Dalton","UCA","El Salvador","$3.00",4,"$12.00"),
    ("800-124-124","Odisea","Homero","losada oceano","Mexico","$3.00",1,"$3.00"),
    ("800-125-127","Yerma","Federico Garcia L","UCA","El salvador","$2.00",3,"$6.00"),
    ("800128-133","Bola de sebo","Guy de M","roxsil","España","$2.00",6,"$12.00"),
    ("800-134-148","La araucana","Alonso de E.","costalia","España","$3.00",15,"$45.00"),
    ("800-149-158","Quijote de la mancha","Miguel de Cervantes","CANOA","El Salvador","$5.00",10,"$50.00"),
    ("800-159-173","Comedia grecolatina","Aristoface, Plauto, Terencio","Editorial Salvadoreña, Hermanos Unidos","El Salvador","$3.00",15,"$45.00"),
    ("800-174-183","Lazarillo de Tormes","_","roxsil","El Salvador","$2.00",10,"$20.00"),
    ("800-184-189","Divina Comedia","Dante Alighieri","alba","España","$40.00",6,"$240.00"),
    ("800-190-192","Cien años de Soledad","Gabriel Garcia Marquez","norma","_","$5.00",3,"$15.00"),
    ("800-193-195","El Decameron","Giovanni","roxsil","El salvador","$2.00",3,"$6.00"),
    ("800-196-197","Tres mujeres al cuadrado","Jose Maria M.","roxsil","El Salvador","$10.00",2,"$20.00"),
    ("800-198-206","El Minimum Vital","Alberto Masferer","publicaciones e imprimicione","El Salvador","$2.00",9,"$18.00"),
    ("800-207-209","Poema Mio Cid","_","roxsil","_","$2.00",3,"$6.00"),
    ("800-210-218","Seis Personajes en Busca de un Autor","Lurdi Pireandella","CANOA","El Salvador","$2.00",9,"$18.00"),
    ("800-219-219","Cuentos de Fantasma","Piubaros","ACENTO","España","$2.00",1,"$2.00"),
    ("800-220-220","mujercitas","Louisa May","INTEGRA","España","$4.00",1,"$4.00"),
    ("800-221-223","Brevisima relacion de la destruccion de la indias","Bartolome de la Casas","INTEGRA","España","$3.00",3,"$9.00"),
    ("800-224-227","Pedro Paramo","Juan Rulfo","_","_","$3.00",4,"$12.00"),
    ("800-215-216","Los Cachorros","Mario Barga Y.","letras hispanicas","","$2.00",2,"$4.00"),
    ("800-216-218","20 Poemas de amor y 1 cancion D","Pablo Neruda","mexicanos unidos","Mexico","$3.00",3,"$9.00"),
    ("800-219-219","Anastasio","Rodrigo Esequel","ROXSIL","El Salvador","$3.00",1,"$3.00"),
    ("800-227-229","El coronel no tiene quien le escriba","Gabriel Garcia M.","sudameircano","argentina","$2.00",3,"$6.00"),
    ("800-230-230","Cronicas de alemania","Rolando elias","publicaciones","El salvador","$3.00",1,"$3.00"),
    ("800-231-232","Libertad bajo palabra","Obtabio Paz","letras hispanicas","España","$3.00",2,"$6.00"),
    ("800-233-233","Marginales de la vida","Arturo Ambrogi","direccion de publicidad","El Salvador","$3.00",1,"$3.00"),
    ("800-234-236","Tradicciones Peruanas","Ricardo Palma","CATEDRA","Madrid","$3.00",3,"$9.00"),
    ("800-237-237","Eduquemonos con nuestros hijos","Nariade Aruchan","direccion de publicidad","El Salvador","$1.50",1,"$1.50"),
    ("800-238-238","Que es el hombre","Martin Buber","fondo de cultura econmica","Mexico","$2.00",1,"$2.00"),
    ("800-239-239","Juegos Peligrosos y otros cuentos","Jose Maria Mendez","norma","El Salvador","$2.00",1,"$2.00"),
    ("800-240-242","Facundo","Domingo F. Sarmiento","Metas","Madrid","$2.00",3,"$6.00"),
    ("800-243-244","Naufragios","Alvar Nuñez","SM","Madrid","$2.00",2,"$4.00"),
    ("800-245-246","La Voragine","Jose Eustacio","losada oceano","Mexico","$3.00",2,"$6.00"),
    ("800-247-248","Un dia en la vida","Manlio Argueta","UCA Esitores","El Salvador","$3.00",2,"$6.00"),
    ("800-249-252","La casa de Bernarda Alba","Federico Garcia Lorca","Juridica","España","$2.00",4,"$8.00"),
    ("800-253-254","La mujer de piedra","Gustavo Adolfo","FONTANA","España","$2.00",2,"$4.00"),
    ("800-255-260","Moliere, El Avaro","","Editores Mexicanas","Mexico","$2.00",6,"$12.00"),
    ("800-261-265","Fausto","Goethe","ALBA","Madrid","$2.00",5,"$10.00"),
    ("800-266-273","La Vida es un sueño","Calderon de la Barca","ALBA","Madrid","$2.00",8,"$16.00"),
    ("800-276-287","EL Burlador de Sevilla","Turso de Molina","ALBA","Madrid","$2.00",12,"$24.00"),
    ("800-288-293","Leyendas","Gustavo Adolfo Becquer","FONTANA","España","$2.00",6,"$12.00"),
    ("800-294-294","El sombrero de tres picos","Pedro A. Alarcon","FONTANA","España","$2.00",1,"$2.00"),
    ("800-295-295","Romance Gitano","Garcia Lorca","","Madrid","$2.00",1,"$2.00"),
    ("800-296-301","Libro del buen amor","Arciprestes de Hita","ALBA","Madrid","$2.00",6,"$12.00"),
    ("800-297-308","El buscon","Francisco de Quevedo","ALBA","Madrid","$2.00",12,"$24.00"),
    ("800-309-310","El Gaucho de Martin Fierro","Jose Hernandez","Integral","Madrid","$2.00",2,"$4.00"),
    ("800-311-316","La persona Buena de Sezuan","Bertolt Brecht","ROXSIL","El Salvador","$2.00",6,"$12.00"),
    ("800-317-318","Comentarios Reales","Inca Garcia de la Vega","Mercedes serna","Madrid","$3.00",2,"$6.00"),
    ("800-318-321","Tricel","Cecar Vallejo","Castilia","Madrid","$2.00",4,"$8.00"),
    ("800-322-331","Marianela","Benito Perez","FONTANA","España","$2.00",10,"$20.00"),
    ("800-332-339","Maria","Jorge Isaacs","Editorial Salvadoreña Hermanos Unidos","El Salvador","$3.00",8,"$24.00"),
    ("800-340-340","Tragedias","Eurípides","Gradifco","Argentina","$4.00",1,"$4.00"),
    ("800-341-345","Hamlet","William S.","Roxsil","El salvador","$2.00",5,"$10.00"),
    ("800-346-352","La divina Comedia","Dante Alighienri","ALBA","Madrid","$3.00",7,"$21.00"),
    ("800-353-357","Literatura Existencialista","Albert Camus","Canoa","El Salvador","$2.00",5,"$10.00"),
    ("800-358-361","Mi madrina","Carlos Luis Fallas","","Costa Rica","$2.00",4,"$8.00"),
    ("800-362-365","Don Alvaro la Fuerza del Sino","Duque de Rivas","Roxil","El Salvador","$2.00",4,"$8.00"),
    ("800-366-379","Luz Negra","Alvan Menen","","","$2.00",14,"$28.00"),
    ("800-380-382","La cancion del pirarata","Jose Esponcedra","clasico","El Salvador","$2.00",3,"$6.00"),
    ("800-383-389","Señor Presidente","Miguel Angel Asturias","","Guatemala","$3.00",7,"$21.00"),
    ("800-390-393","Amalia","Jose Marmol","Editorial Salvadoreña  Hermanos Unidos","Argentina","$3.00",4,"$12.00"),
    ("800-394-395","Poesia Selecta","Lopez de Vega","Catedra","","$2.00",2,"$4.00"),
    ("800-396-397","Cuentos de Amor","Oracio Guiroja","Integral","","$2.00",2,"$4.00"),
    ("800-398-399","Antologia los mejores relatos del siglo de oro","Miguel de Servantes","Alfaguara","","$5.00",2,"$10.00"),
    ("800-400-400","Cuentos","Gustave Flaubert","Edicomunicaciones","España","$3.00",1,"$3.00"),
    ("800-401-401","cuentos","Edgar Allan Poe","Alba","Madrid","$3.00",1,"$3.00"),
    ("800-402-407","libro de buen amor Arcipreste de Hita","Juan Ruiz","Integral","","$5.00",6,"$30.00"),
    ("800-408-409","Antologia Poetica","Pablo Neurura","Santillana","El Salvador","$3.00",2,"$6.00"),
    ("800-410-410","Al pie de la letra","Alex Camppo","Punto Calor","El Salvador","$4.00",1,"$4.00"),
    ("800-411-411","capitulando la vida","alexader campos","","El Salvador","$4.00",1,"$4.00"),
    ("800-412-413","Narrativa / Romatica realista","Edgar Allan Poe","Editorial Canoa","El Salvador","$3.00",2,"$6.00"),
    ("800-414-416","Bartolome de las casa","Edgar Allan Poe","Integral","","$3.00",3,"$9.00"),
    ("800-417-418","Jaragua","Napoleon Rodriguez","UCA Esitores","El Salvador","$3.00",2,"$6.00"),
    ("800-419-427","Seis Personajes en busca de un actor","Luigui Piradello","Conca Editores","España","$2.00",9,"$18.00"),
    ("800-428-429","Los comentarios reales","Garcilazo de la Vega","Clasicos Castalias","España","$8.00",2,"$16.00"),
    ("800-430-486","Una Vida en el cine","Alberto Maferrer","Biblioteca Escolar Presidencial","El Salvador","$2.50",57,"$145.00"),
    ("800-487-509","Jicaras Tristes","Alfredo Espino","Biblioteca Escolar Presidencial","El Salvador","$5.00",23,"$115.00"),
    ("800-510-510","el rostro de la humanidad","jordi sierra i fabra","edisiones sm","madrid","$5.00",1,"$5.00"),
    ("800-511-513","martin fierro","jose hernandez","alba","madrid","$8.00",3,"$24.00"),
    ("800-514-514","masacre","madeleine lagadec","draconia","el salvador","$2.00",1,"$2.00"),
    ("800-515-515","la niña de catarina","daniel ulises rivera ruiz","anonimo","san esteban catarina","$8.00",1,"$8.00"),
    ("800-516-517","eneida","pablo virgilio maron","clasicos universales","españa","$4.00",2,"$8.00"),
    ("800-518-519","los tres mosqueteros","alexandre","ediciones mg","españa","$8.00",2,"$16.00"),
    ("800-520-520","el gato negro","edgar adrian poe","oseano de mexico","mexico","$4.00",1,"$4.00"),
    ("800-521-525","electra","sofocles","alba","madrid","$3.00",5,"$15.00"),
    ("800-526-529","rimas y leyendas","Gustavo Adolfo Becquer","alba","madrid","$5.00",4,"$20.00"),
    ("800-530-531","poemas escogidos","antonio machado","castalia","madrid","$6.00",2,"$12.00"),
    ("800-532-533","la nueve mil y una noche","robert lousi stevenson","edicomunicacion","madrid","$5.00",2,"$10.00"),
    ("800-534-534","doña barbara","romulo gallegos","editorial purrua","mexico","$2.00",1,"$2.00"),
    ("800-535-544","don juan tenorio","jose zorilla","clasicos roxil","el salvador","$2.00",10,"$20.00"),
    ("800-549-555","tragedias griegas","equilo sofocles","editorial salvadoreño, hermanos unidos","mexico","$2.00",7,"$14.00"),
    ("800-556-557","caperucita roja","Manlio Argueta","UCA","El Salavador","$3.00",2,"$6.00"),
    ("800-558-558","esteban echeverria","","norma","","$2.00",1,"$2.00"),
    ("800-559-560","mitos griegos","nathaniel H","Gradifco","","$5.00",2,"$10.00"),
    ("800-561-561","cuentos","Edgar Allan Poe","alba","españa","$3.00",1,"$3.00"),
    ("800-562-564","los testimonios","Roque Dalton","UCA","el salvador","$2.00",3,"$6.00"),
    ("800-565-585","caras tristes","alfredo espino","uca","el salvador","$3.00",21,"$63.00"),
    ("800-586-587","poesias varias","francisco quevedo","letras hispanicas","españa","$4.00",2,"$8.00"),
    ("800-588-591","taberna y otros lugares","roque dalton","uca","El Salvador","$2.00",4,"$8.00"),
    ("800-592-593","poemas humanos","cesar ballejo","clasicos universales","españa","$3.00",2,"$6.00"),
    ("800-594-595","literatura testimonial","francisco thead","magisterio","colombia","$3.00",2,"$6.00"),
    ("800-596-596","juanita la larga","juan valera","edicomunicacion","españa","$3.00",1,"$3.00"),
    ("800-597-597","misioneros con jesus","vicente turri","conbonianos","el salvador","$3.00",1,"$3.00"),
    ("800-598-599","narraciones extraordinarias","edgar adrian poe","roxsil","el salvador","$3.00",2,"$6.00"),
    ("800-560-561","amado nervo en voz baja","Jose Maria M.","letras hispanicas","españa","$2.00",2,"$4.00"),
    ("800-562-562","escritores latinoamaricanos","guillermo m.","","el salvador","$5.00",1,"$5.00"),
    ("800-563-563","los infiernos esplendidos","roller lindos","poesia","el salvador","$4.00",1,"$4.00"),
    ("800-564-564","arcipreste de talabera o corbacho","alfonso martinez","Porrua","mexico","$4.00",1,"$4.00"),
    ("800-565-567","con patada y mordida","alexander campos","","el salvador","$3.00",3,"$9.00"),
    ("800-568-569","cronicas de india","mercedes cerna","letras hispanicas españa","españa","$3.00",2,"$6.00"),
    ("800-570-570","asi vivieron los mayas","demetriosodio","panorama","mexico","$4.00",1,"$4.00"),
    ("800-571-571","maneras de llover","hugo lindo","direccion de publicaciones","el salvador","$2.00",1,"$2.00"),
    ("800-571-571","amadis de gaula","arthuro souto","Porrua","mexico","$4.00",1,"$4.00"),
    ("800-572-572","la increible y triste de la candida erendira","gabriel games marquez","diana","el salvador","$3.00",1,"$3.00"),
    ("800-573-574","viviendo del silencio","alexander campos","punto de color","el salvador","$2.00",2,"$4.00"),
    ("800-575-575","cuentos medievales y renacentistas","gonzalo de berse","popular","","$2.00",1,"$2.00"),
    ("800-576-576","comunicacion en la familia","gloria elena franco","palabras","madrid","$3.00",1,"$3.00"),
    ("800-577-597","el libro del tropico","arthuro ambrogui","Biblioteca Escolar Presidencial","el salvador","$7.50",21,"$157.50"),
    ("800-598-598","tres mujeres ejemplares","miguel de cervantes","norma","boston","$3.00",1,"$3.00"),
    ("800-599-600","fe de la esperanza","david escobar galindo","colección tatau","el salvador","$2.00",2,"$4.00"),
    ("800-601-601","el terremoto de san salvador","pofidio barbas jacob","colección","el salvador","$2.00",1,"$2.00"),
    ("800-602-602","juego brujo","maria alba","nueva palabra","el salvador","$2.00",1,"$2.00"),
    ("800-603-611","Letras II","Dr. Luis Melgar","OXCELOTLAN","El salvador","$5.00",9,"$45.00"),
    ("800-612-621","Lenguaje y Literatura 1º año","Rafael Francisco","ESE. Ediciones","El salvador","$5.00",10,"$50.00"),
    ("800-622-622","Letras II","Miriam Aida Alvarez","ROXSIL","","$5.00",1,"$5.00"),
    ("800-623-623","Letras Centroamericanas","Luis Gallegos","ESE. Ediciones","El salvador","$5.00",1,"$5.00"),
    ("800-624-624","24 poemas Latinoamericanos","Borges, Girando","LOEedicion","Mexico","$4.00",1,"$4.00"),
    ("800-625-625","Sor Juana Ines de la Cruz","Margo Glantz","Grigaldo","Mexico","$4.00",1,"$4.00"),
    ("800-626-627","Historia de la Literatura Nahuatl","Angel Maria","Porrua","Mexico","$8.00",2,"$16.00"),
    ("800-628-628","Letras de Centroamerica","Luis Gallego","","El Salvador","$4.00",1,"$4.00"),
    ("800-629-630","Analisis e Interpretacion letras III","Mirian Aida Alva","ROXSIL","","$5.00",2,"$10.00"),
    ("800-631-631","Letras III","Dr. Luis Melgar","OXCELOTLAN","El Salvador","$5.00",1,"$5.00"),
    ("800-632-633","Introduccion a la Pragmatica","M. Victoria Escan","Ariel S,A","Barcelona","$5.00",2,"$10.00"),
    ("800-634-635","Creatividad Linguistoca","Mauro Rodriguez","Pax Mexico","Mexico","$4.00",2,"$8.00"),
    ("800-636-639","Literatura Universal","Addison Wesley","Pearson Educacion","Mexico","$5.00",4,"$20.00"),
    ("800-640-646","Literatura Universal","","Interamericana","Mexico","$4.00",7,"$28.00"),
    ("800-647-648","Literatura Universal","Antonio de la Torre","Algaida","Madrid","$5.00",2,"$10.00"),
    ("800-649-651","Lenguaje y Literatura","Daniel Altamirana","Santillana","Buenos Aries","$5.00",3,"$15.00"),
    ("800-652-653","Composicion","Dr. Joaquin Añojar","Wilbot","El Salvador","$3.00",2,"$6.00"),
    ("800-654-655","Literatura Mexicana e Iberoamericana","Gonzalo Celorio","Santillana","Mexico","$3.00",2,"$6.00"),
    ("800-656-657","Español 1","Alma Carrasco","Castillo","Monterey","$4.00",2,"$8.00"),
    ("800-658-659","Español 2","Alma Carrasco","Castillo","Monterey","$4.00",2,"$8.00"),
    ("800-660-661","Español 3","Alma Carrasco","Castillo","Monterey","$4.00",2,"$8.00"),
    ("800-662-663","Español 1","Maria Isabel","Castillo","Monterey","$4.00",2,"$8.00"),
    ("800-664-665","Español 2","Maria Isabel","Castillo","Monterey","$4.00",2,"$8.00"),
    ("800-666-666","Mitos y realidades","Katharine Andrade","Fundago","El Salvador","$2.00",1,"$2.00"),
    ("800-667-668","Historia de la vida","Cristiano Bertolucci","EDITEX","España","$2.00",2,"$4.00"),
    ("800-669-669","Que es el Imperialismo","Cesar Sencion","Ediciones Maiz","El Salvador","$6.00",1,"$6.00"),
    ("800-670-670","Lenguaje y literatura 2º Bachillerato","Jorge Galindo","Santillana","El Salvador","$7.00",1,"$7.00"),
    ("800-671-671","Argumento de lengua castellana y literatura","Jose . Pasuela","Santillana","El Salvador","$5.00",1,"$5.00"),
    ("800-672-673","Castellano","Carolina Mayorga","Educar editores","El Salvador","$7.00",2,"$14.00"),
    ("800-674-675","Catellano 9","Carolina Mayorga","Educar editores","El Salvador","$7.00",2,"$14.00"),
    ("800-676-677","Castellano 10","Carolina Mayorga","Educar editores","El Salvador","$7.00",2,"$14.00"),
    ("800-678-678","ARS Nº 13 segunda epoca","","Publicaciones cultural","El Salvador","$4.00",1,"$4.00"),
    ("800-679-679","Catleya Luna","Salarrue","concultura","El Salvador","$3.00",1,"$3.00"),
    ("800-680-681","Voces sin tiempo","Elisa Huezo Paredez","concultura","El Salvador","$3.00",2,"$6.00"),
    ("800-682-682","Tradicion Oral","Gloria Aracely","concultura","El Salvador","$2.00",1,"$2.00"),
    ("800-683-689","20 autores del siglo XX","Julio Ariza","Narcea","Madrid","$3.00",7,"$21.00"),
    ("800-684-685","Donde la va la tilde","Fernando Avila","Eduitorial Norma","Barcelona","$5.00",2,"$10.00"),
    ("800-686-686","Las Cerceles Clandestinas","Ana Guadalupe Martinez","UCA Esitores","El Salvador","$5.00",1,"$5.00"),
    ("800-687-688","Novelas Ejemplares","Miguel de Cervantes","Lñonseller","Buenos Aries","$5.00",2,"$10.00"),
    ("800-689-689","literatura mundial moderna","Gerovon Wilperth","Editorial Gredos","Madrid","$5.00",1,"$5.00"),
    ("800-670-671","Palabra 10 abierta","Rene Hernandez","","","$6.00",2,"$12.00"),
    ("800-672-673","Metodo de Analisis Tecnica de Literatura","Consuelo Roque","","El Salvador","$3.00",2,"$6.00"),
    ("800-674-675","Historia del mundo conteporaneo","Luvano de Privitellio","Santillana","El salvador","$10.00",2,"$20.00"),
    ("800-676-677","La edad de oro","Jose Marti","Integral","","$4.00",2,"$8.00"),
    ("800-678-679","las leguas de diamante","Juana de Barboruo","Catedra","","$3.00",2,"$6.00"),
    ("800-680-681","Lengua Catellana y Literatura","Ignacio Barque","Santillana","El Salvador","$10.00",2,"$20.00"),
    ("800-682-682","Historia Contemporanea","Carlos Gregorio Lopez Bernal","Biblioteca Escolar Presidencial","El Salvador","$5.00",1,"$5.00"),
    ("800683-686","ICNOCUICATL Memoria Poetica","Otoniel Guevara","Edicion Metafora","El Salvador","$5.00",4,"$20.00"),
    ("800687-690","como la hierba taller literario Xibalba  Antologia 1985-2015","Otoniel Guevara","Edicion Metafora","El Salvador","$5.00",4,"$20.00"),
    ("900-001-002","Claves de la Historia Universal","Juan de Dios Gonzalez","Santillana","El Salvador","$5.00",2,"$10.00"),
    ("900-003-003","Protagonistas de la Historia","Juan de Dios Gonzalez","ESPASA","Madrid","$20.00",1,"$20.00"),
    ("900-004-005","Historia de la literatura Española Volumen III","Jesus Menendez","EXEREST","Madrid","$15.00",2,"$30.00"),
    ("900-006-007","Historia de la literatura Española Volumen II","Jesus Menendez","EXEREST","Madrid","$15.00",2,"$30.00"),
    ("900008-008","Historia de Centroamerica","Rodolfo Cardenal","UCA Esitores","El salvador","$10.00",1,"$10.00"),
    ("900-009-009","En la humedad del secreto","Rafael Lara Martinez","concultura","El salvador","$10.00",1,"$10.00"),
    ("900-010-010","Historia de Centroamerica","Rodolfo Cardenal","UCA Esitores","El salvador","$10.00",1,"$10.00"),
    ("900-011-012","Historia Basica de arte Escenico","Cesar Oliva","Catedra","Madrid","$5.00",2,"$10.00"),
    ("900-013-052","Historia I","Ministerio de Educacion","Ministerio de Educacion","El Salvador","$10.00",40,"$400.00"),
    ("900-053-106","Historia y Ecologia de El Salvador Tomo I","Francisco Serrano","Ministerio de Educacion","El salvador","$10.00",54,"$540.00"),
    ("900-107-194","Historia Y Ecologia de El Salvador Tomo II","Francisco Serrano","Ministerio de Educacion","El salvador","$10.00",88,"$880.00"),
    ("900-195-196","Indice Antologico de la poesia","David Escobar Galindo","UCA Esitores","El salvador","$5.00",2,"$10.00"),
    ("900-197-202","Historia General de Centro America","Julio Pinto Soria","flacso","Costa Rica","$5.00",6,"$30.00"),
    ("12351-800-001-002","La ultima guinda","Jose Rutilio Quezada","roxsil","","$4.00",2,"$8.00"),
    ("12351-800-005-016","Luz Negra","Alvan Menen","","","$2.00",12,"$24.00"),
    ("12351-800-017-019","Los de abajo","Mariano Azuela","clasicas de oro","El Salvador","$2.00",3,"$6.00"),
    ("12351-800-020-028","Seis Personajes en Busca de un Autor","Lurdi Pireandella","CANOA","El Salvador","$2.00",9,"$18.00"),
    ("12351-800-029-030","Jaragua","Napoleon Rodriguez","UCA Esitores","El Salvador","$3.00",2,"$6.00"),
    ("12351-800-031-034","La casa de Bernarda Alba","Federico Garcia Lorca","Juridica","España","$2.00",4,"$8.00"),
    ("12351-800-035-039","señor gobernador","Hugo Lindo","concultura","El Salvador","$5.00",5,"$25.00"),
    ("12351-800-040-045","Libro del buen amor","Arciprestes de Hita","ALBA","Madrid","$2.00",6,"$12.00"),
    ("12351-800-046-057","El buscon","Francisco de Quevedo","ALBA","Madrid","$2.00",12,"$24.00"),
    ("12351-800-058-061","La metarmofosis","Ovidio","edicomunicacion","España","$4.00",4,"$16.00"),
    ("12351-800-062-065","Robinson Crusoe","Daniel de Foe","colección fontana","España","$4.00",4,"$16.00"),
    ("12351-800-066-077","don juan tenorio","jose zorilla","clasicos roxil","el salvador","$2.00",12,"$24.00"),
    ("12351-800-079-093","La arahucana","Alonso de E.","costalia","España","$3.00",15,"$45.00"),
    ("12351-800-093-095","El viejo y el mar","Ernest Heminway","educa","Costa Rica","$2.00",3,"$6.00"),
    ("12351-800-097-098","Huasipungo","Jorge Icaza","uca","El salvador","$3.00",2,"$6.00"),
    ("12351-800-099-106","Maria","Jorge Isaacs","Editorial Salvadoreña Hermanos Unidos","El Salvador","$3.00",8,"$24.00"),
    ("12351-800-109-118","Pepita Jimenez","Jaun Valera","clasicos roxil","","$3.00",10,"$30.00"),
    ("12351-800-119-120","Romeo y Julieta","william shakespeare","alba","España","$4.00",2,"$8.00"),
    ("12351-800-121-128","Doña Barbara","Romulo Gallegos","Editorial Purrua","Argentina","$2.00",8,"$16.00"),
    ("12351-800-129-135","Señor Presidente","Miguel Angel Asturias","","Guatemala","$3.00",7,"$21.00"),
    ("12351-800-136-138","Amalia","Jose Marmol","Editorial Salvadoreña  Hermanos Unidos","Argentina","$3.00",3,"$9.00"),
    ("12351-800-139-147","popol vuh","Jose Roberto Cea","canoa editores","El Salvador","$3.00",9,"$27.00"),
    ("12351-800-148-154","Bola de sebo","Guy de M","roxsil","España","$2.00",7,"$14.00"),
    ("12351-800-155-164","Marianela","Benito Perez","FONTANA","España","$2.00",10,"$20.00"),
    ("12351-800-165-169","Poema Mio Cid","","roxsil","","$2.00",5,"$10.00"),
    ("12351-800-170-177","La Vida es un sueño","Calderon de la Barca","ALBA","Madrid","$2.00",8,"$16.00"),
    ("12351-800-178-188","Tragedias  Griegas","","","","$2.00",11,"$22.00"),
    ("12351-800-189-202","Comedia grecolatina","Aristoface, Plauto, Terencio","Editorial Salvadoreña, Hermanos Unidos","El Salvador","$3.00",14,"$42.00"),
    ("12351-800-203-204","El matadero","Esteban Echeverria","CANOA","El salvador","$2.00",2,"$4.00"),
    ("12351-800-205-208","El Jeton","Arturo Ambrogi","UCA Editores","El salvador","$2.00",4,"$8.00"),
    ("12351-800--006","Bodas de Sangre","Federico Garcia Lorca","","El salvador","$2.00",7,"$14.00"),
    ("12351-800--004","Don Alvaro la Fuerza del Sino","Duque de Rivas","Roxil","El Salvador","$2.00",5,"$10.00"),
    ("12351-800--003","El principito","Aintoine de Saint","educa","España","$2.00",4,"$8.00"),
    ("12351-800--002","Hamlet","William S.","Roxsil","El salvador","$2.00",3,"$6.00"),
    ("12351-800--005","La persona Buena de Sezuan","Bertolt Brecht","ROXSIL","El Salvador","$2.00",6,"$12.00"),
    ("12351-800--001","Mondame Bobary","","","","",2,""),
    ("12351-800--002","Ollantay","","publicaciones L","El Salvador","$3.00",3,"$9.00"),
    ("12351-800--011","EL Burlador de Sevilla","Turso de Molina","ALBA","Madrid","$2.00",12,"$24.00"),
    ("12351-800--002","El Gaucho de Martin Fierro","Jose Hernandez","Integral","Madrid","$2.00",3,"$6.00"),
    ("12351-800--010","Quijote de la mancha","Miguel de Cervantes","CANOA","El Salvador","$5.00",11,"$55.00"),
    ("12351-800-251-254","trilce","Cecar Vallejo","Castilia","Madrid","$2.00",4,"$8.00"),
    ("12351-800-255-256","Cartas Relacion(conquista de la Historia nueva de España)","","","","",2,""),
    ("12351-800-257-260","taberna y otros lugares","roque dalton","uca","El Salvador","$2.00",4,"$8.00"),
    ("12351-800-261-262","la nueve mil y una noche","robert lousi stevenson","edicomunicacion","madrid","$5.00",2,"$10.00"),
    ("12351-800-263-264","Narrativa / Romatica realista","Edgar Allan Poe","Editorial Canoa","El Salvador","$3.00",2,"$6.00"),
    ("12351-800-265-266","Platero y Yo","Juan Ramon Jimenez","univercitario centro americano","Costa Rica","$4.00",2,"$8.00"),
    ("12351-800-267-270","Rimas y leyendas","Gustavo Adolfo Becquer","alba","madrid","$5.00",4,"$20.00"),
    ("12351-800-271-274","Como la hierba","Taller literario Xixalba","","El Salvador","$3.00",4,"$12.00"),
    ("12351-800-275-276","24 poemas Latinoamericanos","Borges, Girando","LOEedicion","Mexico","$4.00",2,"$8.00"),
    ("12351-800-277-278","Antologia Poetica","Pablo Neurura","Santillana","El Salvador","$3.00",2,"$6.00"),
    ("12351-800-279-280","Azul  y poemas","","","","",2,""),
    ("12351-800-281-283","El coronel no tiene quien le escriba","Gabriel Garcia M.","sudameircano","argentina","$2.00",3,"$6.00"),
    ("12351-800-284-285","Palabra Abierta 10","","Oxford University","","",2,""),
    ("12351-800-286-287","Palabra Abierta 9","","Oxford University","El Salvador","$3.00",2,"$6.00"),
    ("12351-800-288-289","Insomniosy duermevelas","Mario Benedetti","","","",2,"$8.00"),
    ("12351-800-290-291","La mujer de piedra","Gustavo Adolfo","FONTANA","España","$2.00",2,"$4.00"),
    ("12351-800-292-293","poesia escogidos","antonio machado","castalia","madrid","$6.00",2,"$12.00"),
    ("12351-800-294-295","El sombrero de tres picos","Pedro A. Alarcon","FONTANA","España","$2.00",2,"$4.00"),
    ("12351-800-296-297","Frankentein","Mary w. Shelley","sm","España","$5.00",2,"$10.00"),
    ("12351-800-298-299","El vergonzoso  en el palacio","Tieso de Molina","edicomunicacion","España","$3.00",2,"$6.00"),
    ("12351-800-300-301","Neoclacisismo","","","","",2,""),
    ("12351-800-302-305","Moliere, El Avaro","","Editores Mexicanas","Mexico","$2.00",4,"$8.00"),
    ("12351-800-306-308","Los testimonios","Roque Dalton","UCA","el salvador","$2.00",3,"$6.00"),
    ("12351-800-309-310","Juanita la larga","juan valera","edicomunicacion","españa","$3.00",2,"$6.00"),
    ("12351-800-311-312","Libertad bajo palabra","Obtabio Paz","letras hispanicas","España","$3.00",2,"$6.00"),
    ("12351-800-313-313","Al pie de la letra","alexander campos","Punto Calor","El Salvador","$4.00",1,"$4.00"),
    ("12351-800-314-314","Sor Juana Inés de la Cruz","","","","",1,""),
    ("12351-800-315-316","20 Cartas Neuroticas","Yolanda C. Mart","ROXSIL","","$2.00",2,"$4.00"),
    ("12351-800-317-317","Mujercitas","Louisa May","INTEGRA","España","$4.00",1,"$4.00"),
    ("12351-800-318-318","Amadis de Gaula","arthuro souto","Porrua","mexico","$4.00",1,"$4.00"),
    ("12351-800-318-318","Los infiernos esplendidos","roller lindos","poesia","el salvador","$4.00",1,"$4.00"),
    ("12351-800-319-319","Capitulando la vida","alexader campos","","El Salvador","$4.00",1,"$4.00"),
    ("12351-800--","Libro de buen amor Arcipreste de Hita","Juan Ruiz","Integral","","$5.00",0,"$0.00"),
    ("12351-800-320-320","Cronicas de alemania","Rolando elias","publicaciones","El salvador","$3.00",1,"$3.00"),
    ("12351-800-321-321","El gato negro y otros cuentos","edgar adrian poe","oseano de mexico","mexico","$4.00",1,"$4.00"),
    ("12351-800-322-322","Anastasio","Rodrigo Esequel","ROXSIL","El Salvador","$3.00",1,"$3.00"),
    ("12351-800-323-323","Antologia Critica del cuento Hispanoamericano","","","","",1,""),
    ("12351-800-324-324","Eduquemonos con nuestros hijos","Nariade Aruchan","direccion de publicidad","El Salvador","$1.50",1,"$1.50"),
    ("12351-800-325-325","Fuego brujo","maria alba","nueva palabra","el salvador","$2.00",1,"$2.00"),
    ("12351-800-326-326","Que es el hombre","Martin Buber","fondo de cultura econmica","Mexico","$2.00",1,"$2.00"),
    ("12351-800-327-327","Juegos Peligrosos y otros cuentos","Jose Maria Mendez","norma","El Salvador","$2.00",1,"$2.00"),
    ("12351-800-328-328","Marginales de la vida","Arturo Ambrogi","direccion de publicidad","El Salvador","$3.00",1,"$3.00"),
    ("12351-800-329-329","las Campanas","Charles Dickens","Editotial Norma","","",1,""),
    ("12351-800-330-331","la Voragine","Jose Eustasio Rivera","","","",2,""),
    ("12351-800-332-332","escritores latinoamericanos contemporaneos","Guilermo Morron","","","",1,""),
    ("12351-800-333-334","como redactar un tema","","","","",2,""),
    ("12351-800-335-336","niña de catarina y nostalgia campesina","Daniel Uliss Rivera Ruiz","","El Salvador","",2,""),
    ("12351-800-337-339","Comentarios Reales","Inca Garcilaso de l Vega","Clasicos Castalia","España","$2.00",3,"$6.00"),
    ("12351-800-340-344","Literatura Existencialista","Albert Camus","canoa editores","El Salvador","$1.50",5,""),
    ("12351-800-345-349","Los Nibelungos","","canoa editores","El Salvador","",5,""),
    ("12351-800-350-352","paginas escogidas","Ruben Dario","Ediciones Catedra","España","$2.50",3,""),
    ("12351-800-353-358","Leyendas","Gustavo A. Becker","edicominicacion","españa","$3.00",6,""),
    ("12351-800-359-360","poesia varia","francisco de quevedo","Ediciones Catedra","España","$5.00",2,""),
    ("12351-800-361-362","un dia en la vida","Manlio Argueta","UCA Editores","El Salvador","$1.50",2,""),
    ("12351-800-363-366","Prosas escgidas","Miguel Angel Espino","UCA editores","El Salvador","$1.50",4,""),
    ("12351-800-367-370","La casa de vidrio","Claudia Lars","Biblioteca Basica Salvadorena","El salvador","",4,""),
    ("12351-800-371-373","Facundo","Domingo F Sarmiento","Melsa","España","",3,""),
    ("12351-800-374-378","Fuenteovejuna","Lopez Vega","Clasicos Universales","España","",5,""),
    ("12351-800-379-383","Fausto","Johann Wolfgang","canoa editores","El Salvador","",5,""),
    ("12351-800-384-385","La edad de oro","Jose Marti","Clasicos Universales","España","",2,""),
    ("12351-800-386-388","Con Patada y Mordida","alexander campos","Punto de Color","El Salvador","",3,""),
    ("12351-800-389-390","El Ojo de la Mujer","Gioconda Belli","Ediciones Centroamericanas","Nicaragua","",2,""),
    ("12351-800-391-392","Eneida","Publio Virgilo Maron","Clasicos Universales","españa","",2,""),
    ("12351-800-393-394","En voz baja","Jose Maria Martinez","letras hispanicas","españa","",2,""),
    ("12351-800-395-397","Cien Anos de soledad","Gabriel Garcia M.","Editorial Norma","Colombia","",3,""),
    ("12351-800-398-399","Cenizas de izalco","Darwin J. Flakoll","UCA Editores","El Salvador","",2,""),
    ("12351-800-400-404","Destruccion de las indias","Bartolome de las casas","Colección Pensamiento","El Salvador","",5,""),
    ("12351-800-405-410","Mi Madrina","Carlos Luis Fallas","Canoa editores","El salvador","",7,""),
    ("12351-800-411-411","La Dama de las camelias","Alejandro Dumas","Editorial Norma","Colombia","",0,""),
    ("12351-800-412-413","Tradiciones Peruanas","Ricardo Palma","letras hispanicas","España","",2,""),
    ("12351-800-414-415","Caperucita en la zona Roja","Manlio Argueta","UCA Editores","El Salvador","",2,""),
    ("12351-800-416-418","Pedro Paramo","Juan Rulfo","letras hispanicas","España","",3,""),
    ("12351-800-419-420","Naufragios","Marcos Giralt Torrente","Ediciones Sm","España","",2,""),
    ("12351-800-421-425","La tia tula","Carlos A. Longhurst","letras hispanicas","España","",5,""),
    ("12351-800-426-427","Poesia Selecta","Antonio Carreno","Lestras Hispanicas","España","",2,""),
    ("12351-800-428-428","Odisea","Homero","Editorial Oceano","Mexico","",1,""),
    ("12351-800-429-431","Yerma","Federico Garcia Lorca","canoa editores","El Salvador","",3,""),
    ("12351-800-432-433","Poemas Humanos","Cesar Vallejo","Clasicos Universales","España","",2,""),
    ("12351-800-434-442","El minium vital","Alberto Masferrer","","","",9,""),
    ("12351-800-443-444","Tres Mujeres al cuadrado","Jose Maria Mendez","Clasicos Roxsil","El Salvador","",2,""),
    ("12351-800-445-449","Electra","","Editorial Alba","España","",5,""),
    ("12351-800-450-454","El Decameron","Giovanni Boccaccio","Clasicos Roxsil","El Salvador","",5,""),
    ("12351-800-455-457","Narraciones extraordinarias","Edgar alan Poe","Editorial Juridica Salvadorena","El Salvador","",3,""),
    ("12351-800-458-459","poesia","antonio machado","Editorial Vicens Vives","España","",2,""),
    ("12351-800-460-463","Mitologia de Cuscatlan","Miguel Angel Espino","","El Salvador","",4,""),
    ("12351-800-464-465","Arcipreste de Talavera o Corbacho","Alfonso Martinez de Toledo","Editorial Porrua","Mexico","",2,""),
    ("12351-800-466-470","La Palestina","Fernando de Rojas","direccion de publicaciones e impresos","El Salvador","",5,""),
    ("12351-800-371-472","azul, , el salmo de la pluma. Etc.","Ruben Drio","Editorial Porrua","Mexico","",2,""),
    ("12351-800-473-474","Composicion","Dr. Joaquin Anorca","Ediciones Escolares","España","",2,""),
    ("12351-800-475-476","El coloquio de los perros","Miguel de Cervantes","Direccion de publicaciones e impresos.","El Salvador","",2,""),
    ("12351-800-477-478","Las cuatro estaciones","","Vicens vives","España","",2,""),
    ("12351-800-479-481","Corazon Ladino","Yolanda C. Martinez","Clasicos Roxsil","El Salvador","",3,""),
    ("12351-800-482-485","Ruben Dario","Antologia","Editorial universitaria EDUCA","Costa Rica","",4,""),
    ("12351-800-486-488","Cronicas","Claudia Lars","Litografia e imprenta","El Salvador.","",3,""),
    ("12351-800-489-490","Cuentos de amor de locura y de muerte","Horacio Quiroca","Clasicos Universales","España","",2,""),
    ("12351-800-491-493","Ensayos","Alberto Masferrer","Biblioteca de literatura salvadorena","El Salvador","",3,""),
    ("12351-800-494-497","Aquí se cuentan los cuentos","Hugo Lindo","Biblioteca de literatura salvadorena","El Salvador","",4,""),
    ("12351-800-498-501","Ls Nietos del Jaguar","Pedro Geoffroy Rivas","Biblioteca de literatura salvadorena","El Salvador","",3,""),
    ("12351-800-502-505","Icnocuicatl","","","El Salvador","",4,""),
    ("12351-800-506-506","Manual de la historia de la antigüedad, edad media","Rodolfo Cardenal","UCA Editores","El Salvador","",1,""),
    ("12351-800-507-507","la increible triste histo. De la candida erendira.","Gabriel Garcia M.","Editorial Diana","Mexico","",1,""),
    ("12351-800-508-513","La antigüedad del occidente","","UCA Editores","El Salvador","",6,""),
    ("12351-800-514-515","Antologia de la poesia Barroca","","","","",2,""),
    ("12351-800-516-516","Masacres","","Graficolor","El Salvador","",1,""),
    ("12351-800-517-518","Creatividad lingüística","Mauro Rodriguez Estrada","Editorial Pax","Mexico","",2,""),
    ("12351-800-519-519","Castalia didactica","Bernal Diaz del Castillo","Editorial Castalia","España","",1,""),
    ("12351-800-520-520","Capitulando la vida","alexander campos","Punto Color","El Salvador","",1,""),
    ("12351-800-521-522","Doy fe de la esperanza","David Escobar Galindo","","El Salvador","",2,""),
    ("12351-800-523-523","Recuento de Incertidumbre","Horacio Castellanos Moya","Ediciones Tendencias","El Salvador","",1,""),
    ("12351-800-524-524","Las siete Tragedias","","Editorial Porrua","Mexico","",1,""),
    ("12351-800-525-525","Cuentos Latinoamericanos","","Alfaguara","Mexico","",1,""),
    ("12351-800-526-527","Liberalismo y democracia","Norberto Bobbio","","Argentina","",2,""),
    ("12351-800-528-529","Literatura Testimonial","Francisco Theodosiadis","Editorial Magisterio","Ctolombia","",2,""),
    ("12351-800-530-530","Cuentos de Cipotes","Salarrue","","El Salvador","",1,""),
    ("12351-800-531-531","Cuentos de Fantasmas","Pio Baroja","Acento Editorial","España","",1,""),
    ("12351-800-532-533","Ortografia","Javier Ibanez","","El Salvador","",2,""),
    ("12351-800-534-534","Didactica del Lenguaje","Ricardo Ruben Gonzalez","Editorial Abril Uno","El Salvador","",1,""),
    ("12351-800-535-538","O-Yarkandal","Salarrue","","El Salvador","",4,""),
    ("12351-800-539-539","Cuentos medievales y renacentistas","","Editorial Popular","España","",1,""),
    ("12351-800-540-541","El escarabajo de oro","Edgar Alan Poe","Vicens vives","España","",2,""),
    ("12351-800-542-542","Los Tres Mosqueteros","Alexandre Dumas","","España","",1,""),
    ("12351-800-543-543","Desde El Amor","Maura Echeverria","","El Salvador","",1,""),
    ("12351-800-544-546","Cancion del pirata, el estudiante de salamanca","Jose de Espronceda","Editorial Juridica Salvadorena","El Salvador","",3,""),
    ("12351-800-547-548","Cronicas de Indias","","Lestras Hispanicas","España","",2,""),
    ("12351-800-549-549","Antologia definitiva","Jose Maria Mendez","UCA Editores","El Salvador","",1,""),
    ("12351-800-550-550","Asi vivieron los mayas","Demetrio Sodi","Panorama editorial","Mexico","",1,""),
    ("12351-800-551-551","Teoria de la comunicación","Ismael Vidales","Editorial Limusa","Mexico","",1,""),
    ("12351-800-552-556","Novelas Ejemplares","Miguel de Cervantes","Longseller","Argentina","",5,""),
    ("12351-800-557-558","El desarrollo de la Auto-Estima","L.S. Barksdale","","El Salvador","",2,""),
    ("12351-800-559-559","Libro del buen amor","Juan Ruiz Arcipreste de Hita","Clasicos Universales","España","",1,""),
    ("12351-800-560-560","La voz a ti debida, razon de amor, largo lamento.","Pedro Salinas","letras hispanicas","España","",1,""),
    ("12351-800-561-562","educaccion para la paz","Antonio Monclus, Carmen Saban.","Editorial Sintesis educacion","España","",2,""),
    ("12351-800-563-563","Comunicación en la familia","Gloria Elena Franco","","España","",1,""),
    ("12351-800-564-564","Ensayos de Poesia Revolucionaria de centroamerica","James Iffland","Editorial universitaria EDUCA","Costa Rica","",1,""),
    ("12351-800-565-576","Poeta Soy","Poesia de mujeres Salvadorenas","Biblioteca Escolar Basica","El Salvador","",12,""),
    ("12351-800-577-588","Pobrecito poeta que era yo","Roque Dalton","Biblioteca Escolar Basica","El Salvador","",12,""),
    ("12351-800-589-590","La Muralla China","Frank Kafka","","España","",2,""),
    ("12351-800-591-602","las historias prohibidas del pulgarcito","Roque Dalton","Biblioteca Escolar Basica","El Salvador","",12,""),
    ("12351-800-603-620","Para Ascender al alba","Roque Dalton","Biblioteca Escolar Basica","El Salvador","",18,""),
    ("12351-800-621-640","Miradas para repensar el siglo XX El Salvador","","Biblioteca Basica Escolar","El Salvador","",20,""),
    ("12351-800-641-700","Una vida en el cine","Alberto Masferrer","Biblioteca Basica Escolar","El Salvador","",60,""),
    ("12351-800-701-702","Viviendo del silencio","alexander campos","","El Salvador","",2,""),
    ("12351-800-703-703","Cronicas","Arturo Ambrogi","Biblioteca Basica salvadorena","El Salvador","",1,""),
    ("12351-800-704-705","Ve y Dile Al Pueblo","San Oscar Arnulfo Romero","Biblioteca Basica Escolar","El Salvador","",2,""),
    ("12351-800-706-706","Gramatica Estructural, ortografia y redaccion","Teodoro Ortiz Duenas","Editorial Trillas","Mexico","",1,""),
    ("12351-800-707-707","Fabulas Completas","","Edicomunicaciones","","",1,""),
    ("12351-800-708-708","Romance Gitano","Federico Garcia Lorca","Alianza Editorial","España","",1,""),
    ("12351-800-709-709","El crimen de lord Arthur Savile y Otros cuentos","Oscar Wilde","Clasiccos Universales","España","",1,""),
    ("12351-800-710-710","Cuentos","Gustave Flauber","Clasicos Universales","España","",1,""),
    ("12351-800-711-718","la ventana en el rostro","Roque Dalton","UCA Editores","El Salvador","",8,""),
    ("12351-800-719-719","Misioneros como jesus","","Minsioneros Combobianos","El Salvador","",1,""),
    ("12351-800-720-724","Puta Vieja","Meliton Barba","Istmo Editores","El Salvador","",5,""),
    ("12351-800-725-726","Las escenas cumbres","Jose Roberto Cea","canoa editores","El Salvador","",2,""),
    ("12351-800-727-728","Los cachorros","Mario Vargas Llosa","letras hispanicas","España","",2,""),
    ("12351-800-729-730","Antologia de los mejores relatos del siglo oro","Edgar Allan Poe","Editorial ALFAGUARA","España","",2,""),
    ("12351-800-731-732","Cuentos","Edgar Allan Poe","ALBA","España","",2,""),
    ("12351-800-733-734","Don segundo sombra","Ricardo Guiraldes","Clasicos Universales","España","",2,""),
    ("12351-800-735-735","Dracula","Bran Stoker","Edicomunicaciones","España","",1,""),
    ("12351-800-736-737","La esfinge de los hielos","Julio Verne","Edicomunicaciones","España","",2,""),
    ("12351-800-738-745","la muerte de tortola","Jose maria peralta","","El Salvador","",8,""),
    ("12351-800-746-766","El libro del tropico","Arturo Ambrogi","","El Salvador","",21,""),
    ("12351-800-767-779","El Salvador, historia comtemporanea","Carlos Gregorio Lopez Bernal","Biblioteca Escolar Basica","El Salvador","",13,""),
    ("12351-800-780-838","Cuentos de barro.","Salarrue","","El Salvador","",59,""),
    ("12351-800-839-899","Cuentos y narraciones","Francisco Gavidia","Biblioteca Escolar Basica","El Salvador","",62,""),
    ("12351-800-900-921","Jicararas tristes","Alfredo espino","UCA editores","El Salvador","",22,""),
    ("12351-800-922-923","las lenguas del diamante","Jorge Rodriguez de Padron","Lestras Hispanicas","España","",2,""),
    ("12351-800-924-924","Espuma Recorfortable","Laurence Wichegrod+","susaeta","España","",1,""),
    ("12351-800-925-925","Los secretos de la pasta de sal","Pascale Echeverry","susaeta","España","",1,""),
    ("12351-800-926-930","20 poemas de amor y una cancion desesperada","Pablo Neruda","Editores mexicanos unidos","Mexico","",5,""),
    ("12351-800-931-939","Lazarrillo de Tormes","Anoimo","Clasicos Roxsil","El Salvador","",9,""),
    ("12351-800-940-940","La iliada","Homero","Rial","España","",1,""),
    ("12351-800-941-941","el rostro de la multitud","Jordi Sierra i Fabra","","España","",1,""),
    ("12351-800-942-947","La Divina Comedia","Dante Alighieri","ALBA","España","",6,""),
]

def apply_style():
    s = ttk.Style()
    s.theme_use("clam")
    s.configure("Treeview",
                background=C_WHITE, foreground="#1a1a2e",
                rowheight=34, fieldbackground=C_WHITE,
                font=("Segoe UI", 11), borderwidth=0)
    s.configure("Treeview.Heading",
                background=C_NAVY, foreground=C_WHITE,
                font=("Segoe UI", 11, "bold"), relief="flat", padding=(8,10))
    s.map("Treeview",
          background=[("selected", C_ROW_SEL)],
          foreground=[("selected", C_NAVY)])
    s.map("Treeview.Heading", background=[("active","#243358")])
    s.configure("Vertical.TScrollbar",
                background=C_BG, troughcolor=C_BG,
                arrowcolor=C_NAVY, borderwidth=0)

class BibliotecaApp(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("Biblioteca")
        self.geometry("1200x750")
        self.minsize(1000,620)
        self.configure(bg=C_BG)
        self.update_idletasks()
        sw,sh=self.winfo_screenwidth(),self.winfo_screenheight()
        self.geometry(f"1200x750+{(sw-1200)//2}+{(sh-750)//2}")
        p=resource("icono.png")
        if not os.path.exists(p):
            p=resource("logo.png")
        if os.path.exists(p):
            try:
                img=Image.open(p).resize((64,64),Image.LANCZOS)
                self._ico=ImageTk.PhotoImage(img)
                self.iconphoto(True,self._ico)
            except: pass
        self.font_nav  =("Segoe UI",10,"bold")
        self.font_srch =("Segoe UI",12)
        self.font_btn  =("Segoe UI",11,"bold")
        self.font_hint =("Segoe UI",12,"italic")
        apply_style()
        # ── Estado global del sistema ─────────
        self._libros_extra = []  # libros importados por el usuario (se cargan de BD)
        self._prestamos, self._disponibles = self._load_data()
        self._last_query = ""   # búsqueda persistente entre pestañas
        # libro actualmente en detalle
        self._libro_actual = None
        self._from_search_actual = False
        self._build_navbar()
        self._build_bluebar()
        self.content=tk.Frame(self,bg=C_BG)
        self.content.pack(fill="both",expand=True)
        self._build_footer()
        self._show_inicio()

    # ── Persistencia SQLite ───────────────
    def _init_db(self):
        """Crea las tablas si no existen."""
        con = sqlite3.connect(DB_FILE)
        cur = con.cursor()
        cur.execute("""
            CREATE TABLE IF NOT EXISTS prestamos (
                id          INTEGER PRIMARY KEY AUTOINCREMENT,
                nombre      TEXT,
                nie         TEXT,
                grado       TEXT,
                codigo      TEXT,
                titulo      TEXT,
                autor       TEXT,
                estado_recibido TEXT,
                fecha_prestamo  TEXT,
                fecha_devolucion TEXT,
                devuelto    INTEGER DEFAULT 0
            )
        """)
        cur.execute("""
            CREATE TABLE IF NOT EXISTS disponibles (
                codigo TEXT PRIMARY KEY,
                cantidad INTEGER
            )
        """)
        cur.execute("""
            CREATE TABLE IF NOT EXISTS libros_extra (
                id        INTEGER PRIMARY KEY AUTOINCREMENT,
                codigo    TEXT,
                titulo    TEXT,
                autor     TEXT,
                editorial TEXT,
                pais      TEXT,
                precio    TEXT,
                cantidad  INTEGER,
                total     TEXT
            )
        """)
        con.commit()
        con.close()

    def _load_data(self):
        """Carga préstamos y disponibles desde SQLite.
        La fuente de verdad de disponibles es la tabla `disponibles`.
        Si no existe registro para un código, se calcula desde la cantidad base
        menos los préstamos activos registrados.
        """
        self._init_db()
        # Base: cantidad original de cada libro
        base_cantidad = {row[0]: row[6] for row in INVENTARIO}
        disponibles = dict(base_cantidad)  # copia mutable
        prestamos = []
        try:
            con = sqlite3.connect(DB_FILE)
            con.row_factory = sqlite3.Row
            cur = con.cursor()

            # 1. Cargar préstamos primero
            for row in cur.execute("SELECT * FROM prestamos ORDER BY id"):
                prestamos.append({
                    "_db_id":          row["id"],
                    "nombre":          row["nombre"],
                    "nie":             row["nie"],
                    "grado":           row["grado"],
                    "codigo":          row["codigo"],
                    "titulo":          row["titulo"],
                    "autor":           row["autor"],
                    "estado_recibido": row["estado_recibido"],
                    "fecha_prestamo":  row["fecha_prestamo"],
                    "fecha_devolucion":row["fecha_devolucion"],
                    "devuelto":        bool(row["devuelto"]),
                })

            # 2. Cargar libros importados
            for row in cur.execute("SELECT codigo,titulo,autor,editorial,pais,precio,cantidad,total FROM libros_extra ORDER BY id"):
                entry = (row["codigo"],row["titulo"],row["autor"],row["editorial"],
                         row["pais"],row["precio"],row["cantidad"],row["total"])
                self._libros_extra.append(entry)
                if row["codigo"] not in base_cantidad:
                    base_cantidad[row["codigo"]] = row["cantidad"]
                    disponibles[row["codigo"]] = row["cantidad"]

            # 3. Recalcular disponibles desde cero:
            #    disponible = base - prestamos_activos_no_devueltos
            prestamos_activos = {}
            for p in prestamos:
                if not p["devuelto"]:
                    prestamos_activos[p["codigo"]] = prestamos_activos.get(p["codigo"], 0) + 1

            for codigo, activos in prestamos_activos.items():
                base = base_cantidad.get(codigo, 0)
                disponibles[codigo] = max(0, base - activos)

            # 4. Persistir los disponibles recalculados en BD (corrige inconsistencias)
            cur.executemany("""
                INSERT INTO disponibles (codigo, cantidad) VALUES (?,?)
                ON CONFLICT(codigo) DO UPDATE SET cantidad=excluded.cantidad
            """, list(disponibles.items()))
            con.commit()
            con.close()
        except Exception as e:
            messagebox.showerror("Error BD", f"No se pudo cargar la base de datos:\n{e}")
        return prestamos, disponibles

    def _save_prestamo(self, p):
        """Inserta un nuevo préstamo en SQLite y guarda su id."""
        try:
            con = sqlite3.connect(DB_FILE)
            cur = con.cursor()
            cur.execute("""
                INSERT INTO prestamos
                (nombre,nie,grado,codigo,titulo,autor,estado_recibido,
                 fecha_prestamo,fecha_devolucion,devuelto)
                VALUES (?,?,?,?,?,?,?,?,?,?)
            """, (p["nombre"], p["nie"], p["grado"], p["codigo"],
                  p["titulo"], p["autor"], p["estado_recibido"],
                  p["fecha_prestamo"], p["fecha_devolucion"],
                  1 if p["devuelto"] else 0))
            p["_db_id"] = cur.lastrowid
            con.commit()
            con.close()
        except Exception as e:
            messagebox.showerror("Error BD", f"No se pudo guardar:\n{e}")

    def _update_prestamo(self, p):
        """Actualiza el campo devuelto de un préstamo."""
        try:
            con = sqlite3.connect(DB_FILE)
            cur = con.cursor()
            cur.execute("UPDATE prestamos SET devuelto=? WHERE id=?",
                        (1 if p["devuelto"] else 0, p["_db_id"]))
            con.commit()
            con.close()
        except Exception as e:
            messagebox.showerror("Error BD", f"No se pudo actualizar:\n{e}")

    def _delete_prestamo(self, p):
        """Elimina un préstamo de la BD."""
        try:
            con = sqlite3.connect(DB_FILE)
            cur = con.cursor()
            cur.execute("DELETE FROM prestamos WHERE id=?", (p["_db_id"],))
            con.commit()
            con.close()
        except Exception as e:
            messagebox.showerror("Error BD", f"No se pudo eliminar:\n{e}")

    def _save_disponible(self, codigo):
        """Persiste la cantidad disponible de un código."""
        try:
            con = sqlite3.connect(DB_FILE)
            cur = con.cursor()
            cur.execute("""
                INSERT INTO disponibles (codigo, cantidad) VALUES (?,?)
                ON CONFLICT(codigo) DO UPDATE SET cantidad=excluded.cantidad
            """, (codigo, self._disponibles[codigo]))
            con.commit()
            con.close()
        except Exception as e:
            messagebox.showerror("Error BD", f"No se pudo guardar disponible:\n{e}")

    def _save_data(self):
        """Compatibilidad: guarda todos los disponibles (llamada legacy)."""
        try:
            con = sqlite3.connect(DB_FILE)
            cur = con.cursor()
            cur.executemany("""
                INSERT INTO disponibles (codigo, cantidad) VALUES (?,?)
                ON CONFLICT(codigo) DO UPDATE SET cantidad=excluded.cantidad
            """, [(k, v) for k, v in self._disponibles.items()])
            con.commit()
            con.close()
        except Exception as e:
            messagebox.showerror("Error BD", f"No se pudo guardar:\n{e}")

    def _build_footer(self):
        footer = tk.Frame(self, bg=C_WHITE, height=32)
        footer.pack(fill="x", side="bottom")
        footer.pack_propagate(False)
        tk.Frame(footer, bg="#e0e4ec", height=1).pack(fill="x", side="top")
        tk.Label(footer,
                 text="© 2026 ESIT Servicio Social — Sistema de Gestión de Biblioteca Escolar.",
                 bg=C_WHITE, fg="#aaaaaa",
                 font=("Segoe UI", 9)).pack(expand=True)

    def _build_navbar(self):
        nav=tk.Frame(self,bg=C_NAVY,height=90)
        nav.pack(fill="x")
        nav.pack_propagate(False)
        lf=tk.Frame(nav,bg=C_NAVY)
        lf.pack(side="left",padx=(16,10),pady=8)
        p=resource("logo.png")
        if os.path.exists(p):
            try:
                img=Image.open(p).resize((68,68),Image.LANCZOS)
                self._logo=ImageTk.PhotoImage(img)
                tk.Label(lf,image=self._logo,bg=C_NAVY).pack()
            except: tk.Label(lf,text="IN",bg=C_NAVY,fg=C_GOLD,font=("Georgia",22,"bold")).pack()
        else: tk.Label(lf,text="IN",bg=C_NAVY,fg=C_GOLD,font=("Georgia",22,"bold")).pack()
        tf=tk.Frame(nav,bg=C_NAVY)
        tf.pack(side="left",pady=8)
        tk.Label(tf,text="Instituto Nacional Dr. Pedro Miguel Rivera Damas",
                 bg=C_NAVY,fg=C_WHITE,font=("Georgia",18,"bold")).pack(anchor="w")
        tk.Frame(nav,bg=C_GOLD,width=2).pack(side="left",fill="y",padx=20,pady=12)
        nr=tk.Frame(nav,bg=C_NAVY)
        nr.pack(side="right",padx=24,fill="y")
        self._navbtns={}
        self._active=tk.StringVar(value="INICIO")
        for lbl in ["INICIO","INVENTARIO","PRESTAMOS"]:
            bf=tk.Frame(nr,bg=C_NAVY)
            bf.pack(side="left",padx=6,fill="y")
            b=tk.Label(bf,text=lbl,bg=C_NAVY,fg=C_WHITE,
                       font=self.font_nav,cursor="hand2",padx=10)
            b.pack(expand=True,fill="both")
            ul=tk.Frame(bf,bg=C_NAVY,height=3)
            ul.pack(fill="x")
            b.bind("<Button-1>",lambda e,l=lbl:self._nav_click(l))
            b.bind("<Enter>",lambda e,b=b,u=ul,l=lbl:self._nav_hover(b,u,l,True))
            b.bind("<Leave>",lambda e,b=b,u=ul,l=lbl:self._nav_hover(b,u,l,False))
            self._navbtns[lbl]=(b,ul)
        self._nav_hi("INICIO")

    def _nav_hover(self,btn,ul,lbl,entering):
        a=self._active.get()
        if entering:
            btn.config(fg=C_GOLD_LT)
            if lbl!=a: ul.config(bg=C_GOLD_LT)
        else:
            btn.config(fg=C_WHITE)
            if lbl!=a: ul.config(bg=C_NAVY)

    def _nav_hi(self,lbl):
        for k,(b,u) in self._navbtns.items():
            if k==lbl: b.config(fg=C_GOLD); u.config(bg=C_GOLD)
            else: b.config(fg=C_WHITE); u.config(bg=C_NAVY)

    def _nav_click(self,lbl):
        self._active.set(lbl); self._nav_hi(lbl)
        if lbl == "INICIO":
            self._show_inicio(restore_query=self._last_query or None)
        elif lbl == "INVENTARIO":
            self._show_inventario()
        else:
            self._show_prestamos()

    def _build_bluebar(self):
        bar=tk.Frame(self,bg=C_BLUE_BAR,height=38)
        bar.pack(fill="x"); bar.pack_propagate(False)
        tk.Label(bar,text="B  I  B  L  I  O  T  E  C  A",
                 bg=C_BLUE_BAR,fg=C_WHITE,font=("Segoe UI",13,"bold")).pack(expand=True)

    def _clear(self):
        for w in self.content.winfo_children(): w.destroy()

    # ── INICIO ────────────────────────────────
    def _show_inicio(self, restore_query=None):
        self._clear()
        page=tk.Frame(self.content,bg=C_BG)
        page.pack(fill="both",expand=True)

        # ── Barra búsqueda centrada ──────────
        search_section = tk.Frame(page, bg=C_BG)
        search_section.pack(pady=(34,0))

        bar_outer = tk.Frame(search_section, bg="#c8cdd8")
        bar_outer.pack()
        bar_inner = tk.Frame(bar_outer, bg=C_WHITE)
        bar_inner.pack(padx=1, pady=1)

        PH="Buscar por título, autor o código..."
        self._sv=tk.StringVar()
        ent=tk.Entry(bar_inner, textvariable=self._sv,
                     font=("Segoe UI",13),
                     bg=C_WHITE, fg="#333",
                     insertbackground=C_NAVY,
                     relief="flat", bd=0, width=48)
        ent.pack(side="left", ipady=11, padx=(14,0))

        if restore_query:
            ent.insert(0, restore_query)
            ent.config(fg='#333')
        else:
            ent.insert(0, PH)
            ent.config(fg=C_TEXT_GRAY)

        tk.Frame(bar_inner, bg="#e0e4ec", width=1).pack(side="left", fill="y", pady=6)

        def fi(e):
            if ent.get()==PH: ent.delete(0,"end"); ent.config(fg="#333")
        def fo(e):
            if not ent.get().strip(): ent.insert(0,PH); ent.config(fg=C_TEXT_GRAY)
        def ch(*_):
            q=self._sv.get().strip()
            if not q or q==PH: self._show_ph()
            else: self._do_search(q)

        ent.bind("<FocusIn>", fi)
        ent.bind("<FocusOut>", fo)
        self._sv.trace_add("write", ch)

        btn=tk.Button(bar_inner, text="  Buscar  ",
                      bg=C_GOLD_BTN, fg=C_WHITE,
                      font=("Segoe UI",12,"bold"),
                      relief="flat", bd=0,
                      activebackground=C_GOLD_LT,
                      activeforeground=C_WHITE,
                      cursor="hand2",
                      command=ch)
        btn.pack(side="left", ipady=11, padx=(0,0))
        btn.bind("<Enter>", lambda e: btn.config(bg=C_GOLD_LT))
        btn.bind("<Leave>", lambda e: btn.config(bg=C_GOLD_BTN))

        self._rf=tk.Frame(page,bg=C_BG)
        self._rf.pack(fill="both",expand=True,padx=20,pady=(18,10))
        if restore_query:
            self._do_search(restore_query)
        else:
            self._show_ph()

    def _show_ph(self):
        self._last_query = ""   # se borró la búsqueda
        for w in self._rf.winfo_children(): w.destroy()
        p=resource("libro.png")
        if os.path.exists(p):
            try:
                img=Image.open(p).convert("RGBA")
                img.putdata([(r,g,b,0) if r<30 and g<30 and b<30 else (r,g,b,a)
                             for r,g,b,a in img.getdata()])
                img=img.resize((220,170),Image.LANCZOS)
                self._lt=ImageTk.PhotoImage(img)
                tk.Label(self._rf,image=self._lt,bg=C_BG).pack(pady=(50,14))
            except: self._fallback_book()
        else: self._fallback_book()
        tk.Label(self._rf,text="Utiliza el cuadro de búsqueda para encontrar libros",
                 bg=C_BG,fg=C_TEXT_GRAY,font=self.font_hint).pack()

    def _fallback_book(self):
        c=tk.Canvas(self._rf,width=220,height=170,bg=C_BG,highlightthickness=0)
        c.pack(pady=(50,14))
        c.create_rectangle(18,20,208,158,fill="#c0c0c0",outline="")
        c.create_rectangle(15,15,110,155,fill=C_NAVY,outline=C_GOLD,width=2)
        c.create_rectangle(110,15,205,155,fill=C_NAVY,outline=C_GOLD,width=2)
        c.create_text(62,85,text="I",fill=C_GOLD,font=("Georgia",52,"bold"))
        c.create_text(157,85,text="N",fill=C_GOLD,font=("Georgia",52,"bold"))
        c.create_line(110,15,110,155,fill=C_GOLD,width=3)

    def _do_search(self,query):
        self._last_query = query
        for w in self._rf.winfo_children(): w.destroy()
        q=query.lower()
        res=[r for r in self._all_books() if q in r[0].lower() or q in r[1].lower()
             or q in r[2].lower() or q in r[3].lower() or q in r[4].lower()]
        if not res:
            tk.Label(self._rf,text=f'No se encontraron resultados para "{query}"',
                     bg=C_BG,fg=C_TEXT_GRAY,font=self.font_hint).pack(pady=60)
            return
        tk.Label(self._rf,text=f"  {len(res)} resultado(s) encontrado(s)",
                 bg=C_BG,fg=C_NAVY,font=("Segoe UI",11,"bold")).pack(anchor="w",pady=(0,6))
        self._render_table(self._rf,res,from_search=True)

    def _render_table(self,parent,rows,from_search=False):
        cols=("N°","CÓDIGO","TÍTULO","AUTOR","EDITORIAL","PAÍS","PRECIO","CANTIDAD","TOTAL")
        widths=(45,115,290,185,140,105,72,80,82)
        wrap=tk.Frame(parent,bg=C_BG)
        wrap.pack(fill="both",expand=True)
        tv=ttk.Treeview(wrap,columns=cols,show="headings",selectmode="browse")
        vsb=ttk.Scrollbar(wrap,orient="vertical",command=tv.yview,style="Vertical.TScrollbar")
        tv.configure(yscrollcommand=vsb.set)
        vsb.pack(side="right",fill="y")
        tv.pack(side="left",fill="both",expand=True)
        for col,w in zip(cols,widths):
            tv.heading(col,text=col,anchor="center")
            anch="w" if col in ("TÍTULO","AUTOR","EDITORIAL") else "center"
            tv.column(col,width=w,minwidth=w,anchor=anch,stretch=(col=="TÍTULO"))
        tv.tag_configure("odd",background=C_ROW_ODD)
        tv.tag_configure("even",background=C_ROW_EVEN)
        # Mapa iid -> fila de datos original
        self._table_rows={}
        for i,row in enumerate(rows,1):
            tag="odd" if i%2 else "even"
            iid=tv.insert("","end",values=(i,)+row,tags=(tag,))
            self._table_rows[iid]=row
        # Tooltip "doble clic para ver detalle"
        hint=tk.Label(parent,
                      text="  Doble clic en un libro para ver su detalle",
                      bg=C_BG,fg=C_TEXT_GRAY,font=("Segoe UI",9,"italic"))
        hint.pack(anchor="w",pady=(3,0))
        # Evento doble clic
        tv.bind("<Double-1>",lambda e,t=tv,fs=from_search:self._on_book_dblclick(t,fs))

    def _on_book_dblclick(self,tv,from_search):
        sel=tv.selection()
        if not sel: return
        row=self._table_rows.get(sel[0])
        if row: self._show_detalle(row,from_search)

    # ── DETALLE DEL LIBRO ─────────────────────
    def _show_detalle(self,row,from_search=False):
        self._clear()
        self._libro_actual = row
        self._from_search_actual = from_search
        codigo,titulo,autor,editorial,pais,precio,cantidad,total=row

        # Pantalla completa sin márgenes exteriores
        page=tk.Frame(self.content,bg=C_WHITE)
        page.pack(fill="both",expand=True)

        # ── Franja superior azul marino con título ─
        top_banner=tk.Frame(page,bg=C_NAVY)
        top_banner.pack(fill="x",padx=0,pady=0)
        tk.Label(top_banner,text=titulo,
                 bg=C_NAVY,fg=C_WHITE,
                 font=("Georgia",22,"bold"),
                 wraplength=900,justify="center").pack(pady=(22,18),padx=40)

        # Franja dorada fina
        tk.Frame(page,bg=C_GOLD,height=3).pack(fill="x")

        # ── Cuerpo principal ─────────────────────
        body=tk.Frame(page,bg=C_WHITE)
        body.pack(fill="both",expand=True,padx=0,pady=0)

        # Columna izquierda — imagen grande
        left_col=tk.Frame(body,bg=C_WHITE,width=280)
        left_col.pack(side="left",fill="y",padx=(40,30),pady=30)
        left_col.pack_propagate(False)

        # Imagen libro grande
        CW,CH=240,320
        canvas=tk.Canvas(left_col,width=CW,height=CH,
                         bg=C_WHITE,highlightthickness=0)
        canvas.pack(pady=(10,0))
        # Sombra
        canvas.create_rectangle(10,10,CW-2,CH-2,fill="#c8cdd8",outline="")
        # Tapa
        canvas.create_rectangle(4,4,CW-8,CH-8,fill=C_NAVY,outline="#0d1a33",width=1)
        # Lomo
        canvas.create_rectangle(4,4,28,CH-8,fill="#243358",outline="#0d1a33",width=1)
        # Franja dorada lomo
        canvas.create_rectangle(28,4,34,CH-8,fill=C_GOLD,outline="")
        # Portada interior
        canvas.create_rectangle(42,22,CW-16,CH-28,fill="#f5f7fa",outline="#c8cdd8",width=1)
        # Líneas decorativas portada
        canvas.create_line(60,80,CW-32,80,fill="#d0d4dc",width=1)
        canvas.create_line(60,CH//2,CW-32,CH//2,fill="#d0d4dc",width=1)
        canvas.create_line(60,CH-70,CW-32,CH-70,fill="#d0d4dc",width=1)
        # Texto LIBRO
        canvas.create_text(CW//2+10,CH//2-20,text="LIBRO",
                           fill=C_NAVY,font=("Georgia",22,"bold"))
        # Código
        short_code=codigo.split("-")[-1] if "-" in codigo else codigo
        canvas.create_text(CW//2+10,CH-18,text=short_code,
                           fill=C_GOLD,font=("Segoe UI",10,"bold"))

        # Separador vertical
        tk.Frame(body,bg="#e8edf5",width=1).pack(side="left",fill="y",pady=20)

        # Columna central — información
        mid_col=tk.Frame(body,bg=C_WHITE)
        mid_col.pack(side="left",fill="both",expand=True,padx=(30,20),pady=30)

        def info_row(label,value):
            if not value or str(value).strip() in ("","None","nan","-------",".------","-----","—"):
                value="—"
            rf=tk.Frame(mid_col,bg=C_WHITE)
            rf.pack(anchor="w",pady=13,fill="x")
            tk.Label(rf,text=f"{label}",bg=C_WHITE,fg="#999",
                     font=("Segoe UI",13),width=12,anchor="w").pack(side="left")
            tk.Frame(rf,bg="#e8edf5",width=2).pack(side="left",fill="y",padx=10)
            tk.Label(rf,text=str(value),bg=C_WHITE,fg=C_NAVY,
                     font=("Segoe UI",16,"bold"),anchor="w",
                     wraplength=420,justify="left").pack(side="left")

        info_row("Código",    codigo)
        info_row("Autor",     autor)
        info_row("Editorial", editorial)
        info_row("País",      pais)
        info_row("Precio",    precio)
        info_row("Total",     total)

        # Separador vertical
        tk.Frame(body,bg="#e8edf5",width=1).pack(side="left",fill="y",pady=20)

        # Columna derecha — estadísticas
        right_col=tk.Frame(body,bg=C_WHITE,width=220)
        right_col.pack(side="left",fill="y",padx=(20,40),pady=30)
        right_col.pack_propagate(False)

        def stat_box(parent,label,value,color,bg_color):
            box=tk.Frame(parent,bg=bg_color,
                         highlightbackground=color,highlightthickness=2)
            box.pack(fill="x",pady=10,ipady=16)
            tk.Label(box,text=label,bg=bg_color,fg=color,
                     font=("Segoe UI",11,"bold")).pack(pady=(12,4))
            tk.Label(box,text=str(value),bg=bg_color,fg=color,
                     font=("Segoe UI",42,"bold")).pack()
            tk.Frame(box,bg=bg_color,height=10).pack()

        stat_box(right_col,"CANTIDAD TOTAL",cantidad,C_NAVY,"#f0f4fa")

        disp_val=self._disponibles.get(codigo,cantidad)
        if disp_val<=0:
            disp_color="#c0392b"; disp_bg="#fff0f0"; disp_txt="AGOTADO"
            disp_font=("Segoe UI",22,"bold")
        else:
            disp_color="#2e7d32"; disp_bg="#f0faf2"; disp_txt=str(disp_val)
            disp_font=("Segoe UI",42,"bold")

        dbox=tk.Frame(right_col,bg=disp_bg,
                      highlightbackground=disp_color,highlightthickness=2)
        dbox.pack(fill="x",pady=10,ipady=16)
        tk.Label(dbox,text="DISPONIBLES",bg=disp_bg,fg=disp_color,
                 font=("Segoe UI",11,"bold")).pack(pady=(12,4))
        self._disp_lbl=tk.Label(dbox,text=disp_txt,bg=disp_bg,fg=disp_color,
                                font=disp_font)
        self._disp_lbl.pack()
        tk.Frame(dbox,bg=disp_bg,height=10).pack()

        # ── Franja de botones fija al fondo ──────
        tk.Frame(page,bg="#e8edf5",height=1).pack(fill="x")
        btn_area=tk.Frame(page,bg=C_WHITE)
        btn_area.pack(pady=18)

        def make_btn(parent,text,bg,hover,cmd):
            b=tk.Button(parent,text=text,bg=bg,fg=C_WHITE,
                        font=("Segoe UI",12,"bold"),
                        relief="flat",bd=0,
                        activebackground=hover,activeforeground=C_WHITE,
                        cursor="hand2",padx=30,pady=12,command=cmd)
            b.pack(side="left",padx=8)
            b.bind("<Enter>",lambda e:b.config(bg=hover))
            b.bind("<Leave>",lambda e:b.config(bg=bg))
            return b

        make_btn(btn_area,"📋  Prestar libro",C_NAVY,"#243358",
                 lambda r=row,fs=from_search: self._show_formulario_prestamo(r,fs))

        if not from_search:
            make_btn(btn_area,"✏  Editar libro","#5c6bc0","#3949ab",
                     lambda r=row,fs=from_search: self._show_editar_libro(r,fs))

        def regresar():
            if from_search:
                q=getattr(self,"_last_query",None)
                self._show_inicio(restore_query=q)
            else:
                self._show_inventario()

        make_btn(btn_area,"← Regresar",C_GOLD_BTN,C_GOLD_LT,regresar)

    # ── FORMULARIO DE PRÉSTAMO ───────────────
    def _show_formulario_prestamo(self, row=None, from_search=False):
        if row is None:
            row = self._libro_actual
        if from_search is False:
            from_search = self._from_search_actual
        self._clear()
        codigo,titulo,autor,editorial,pais,precio,cantidad,total = row

        # Verificar disponibilidad
        disp = self._disponibles.get(codigo, cantidad)
        if disp <= 0:
            messagebox.showwarning("Sin disponibilidad",
                f'"{titulo}" no tiene ejemplares disponibles.')
            self._show_detalle(row, from_search)
            return

        # ── Página con scroll ────────────────
        outer = tk.Frame(self.content, bg=C_BG)
        outer.pack(fill="both", expand=True)

        canvas_scroll = tk.Canvas(outer, bg=C_BG, highlightthickness=0)
        vsb = ttk.Scrollbar(outer, orient="vertical", command=canvas_scroll.yview)
        canvas_scroll.configure(yscrollcommand=vsb.set)
        vsb.pack(side="right", fill="y")
        canvas_scroll.pack(side="left", fill="both", expand=True)

        page = tk.Frame(canvas_scroll, bg=C_BG)
        win_id = canvas_scroll.create_window((0,0), window=page, anchor="nw")

        def on_configure(e):
            canvas_scroll.configure(scrollregion=canvas_scroll.bbox("all"))
        def on_canvas_resize(e):
            canvas_scroll.itemconfig(win_id, width=e.width)
        page.bind("<Configure>", on_configure)
        canvas_scroll.bind("<Configure>", on_canvas_resize)
        canvas_scroll.bind_all("<MouseWheel>",
            lambda e: canvas_scroll.yview_scroll(int(-1*(e.delta/120)),"units"))

        # ── Tarjeta blanca ───────────────────
        card = tk.Frame(page, bg=C_WHITE,
                        highlightbackground="#d0d4dc", highlightthickness=1)
        card.pack(fill="both", expand=True, padx=30, pady=20)

        # ── Encabezado ───────────────────────
        tk.Label(card, text="INSTITUTO NACIONAL DR. PEDRO MIGUEL RIVERA DAMAS",
                 bg=C_WHITE, fg=C_NAVY,
                 font=("Georgia", 13, "bold")).pack(pady=(24,2))
        tk.Label(card, text="BIBLIOTECA ESCOLAR",
                 bg=C_WHITE, fg=C_GOLD,
                 font=("Segoe UI", 11, "bold")).pack()
        tk.Frame(card, bg="#e0e4ec", height=1).pack(fill="x", padx=30, pady=10)
        tk.Label(card, text="FORMULARIO DE PRÉSTAMO DE LIBROS",
                 bg=C_WHITE, fg="#1565c0",
                 font=("Segoe UI", 16, "bold")).pack(pady=(0,16))

        # ── Helper para secciones ────────────
        def section_header(parent, icon, text, color="#1565c0"):
            f = tk.Frame(parent, bg=C_WHITE)
            f.pack(fill="x", padx=30, pady=(16,6))
            tk.Label(f, text=f"{icon}  {text}",
                     bg=C_WHITE, fg=color,
                     font=("Segoe UI", 12, "bold")).pack(anchor="w")
            tk.Frame(parent, bg="#e8edf5", height=1).pack(fill="x", padx=30)

        def field_label(parent, text):
            tk.Label(parent, text=text,
                     bg=C_WHITE, fg="#333",
                     font=("Segoe UI", 12, "bold")).pack(anchor="w", padx=30, pady=(10,2))

        def entry_field(parent, placeholder="", var=None, readonly=False, fg_color="#1a1a2e"):
            if var is None: var = tk.StringVar()
            f = tk.Frame(parent, bg="#e8edf5",
                         highlightbackground="#ccd0dc", highlightthickness=1)
            f.pack(fill="x", padx=30, pady=(0,4))
            state = "readonly" if readonly else "normal"
            ent = tk.Entry(f, textvariable=var,
                           font=("Segoe UI", 12),
                           bg="#f8fafd" if readonly else C_WHITE,
                           fg=fg_color,
                           relief="flat", bd=8,
                           readonlybackground="#f0f4fa",
                           state=state)
            ent.pack(fill="x", ipady=6)
            if placeholder and not var.get():
                ent.insert(0, placeholder)
                ent.config(fg="#aaa")
                def fi(e, ent=ent, ph=placeholder, var=var):
                    if ent.get() == ph:
                        ent.delete(0, "end"); ent.config(fg="#1a1a2e")
                def fo(e, ent=ent, ph=placeholder):
                    if not ent.get().strip():
                        ent.insert(0, ph); ent.config(fg="#aaa")
                ent.bind("<FocusIn>", fi)
                ent.bind("<FocusOut>", fo)
            return var, ent

        def combo_field(parent, values, var=None):
            if var is None: var = tk.StringVar(value=values[0])
            f = tk.Frame(parent, bg="#e8edf5",
                         highlightbackground="#ccd0dc", highlightthickness=1)
            f.pack(fill="x", padx=30, pady=(0,4))
            cb = ttk.Combobox(f, textvariable=var, values=values,
                              font=("Segoe UI", 12),
                              state="readonly")
            cb.pack(fill="x", ipady=5)
            return var

        # ── Calendario popup ─────────────────
        def make_date_field(parent, initial_date):
            var = tk.StringVar(value=initial_date.strftime("%d/%m/%Y"))
            row_f = tk.Frame(parent, bg=C_WHITE)
            row_f.pack(fill="x", padx=30, pady=(0,4))

            entry_frame = tk.Frame(row_f, bg="#e8edf5",
                                   highlightbackground="#ccd0dc", highlightthickness=1)
            entry_frame.pack(side="left", fill="x", expand=True)
            ent = tk.Entry(entry_frame, textvariable=var,
                           font=("Segoe UI", 12), bg=C_WHITE,
                           fg="#1a1a2e", relief="flat", bd=8)
            ent.pack(fill="x", ipady=6)

            def open_cal(v=var, e=ent):
                _popup_calendar(e.winfo_rootx(),
                                e.winfo_rooty()+e.winfo_height(), v)

            cal_btn = tk.Button(row_f, text="📅",
                                bg=C_NAVY, fg=C_WHITE,
                                font=("Segoe UI", 13),
                                relief="flat", bd=0, padx=10, pady=6,
                                cursor="hand2", command=open_cal)
            cal_btn.pack(side="left", padx=(6,0))
            cal_btn.bind("<Enter>", lambda e: cal_btn.config(bg="#243358"))
            cal_btn.bind("<Leave>", lambda e: cal_btn.config(bg=C_NAVY))
            return var

        def _popup_calendar(x, y, var):
            top = tk.Toplevel(self)
            top.wm_overrideredirect(True)
            top.geometry(f"+{x}+{y}")
            top.configure(bg=C_NAVY)

            try:
                parts = var.get().split("/")
                cur = date(int(parts[2]), int(parts[1]), int(parts[0]))
            except:
                cur = date.today()

            cal_state = {"year": cur.year, "month": cur.month}

            frame = tk.Frame(top, bg=C_WHITE,
                             highlightbackground=C_NAVY, highlightthickness=2)
            frame.pack()

            hdr_f = tk.Frame(frame, bg=C_NAVY)
            hdr_f.pack(fill="x")

            month_names = ["Enero","Febrero","Marzo","Abril","Mayo","Junio",
                           "Julio","Agosto","Septiembre","Octubre","Noviembre","Diciembre"]

            month_lbl = tk.Label(hdr_f, text="", bg=C_NAVY, fg=C_WHITE,
                                 font=("Segoe UI", 11, "bold"))
            month_lbl.pack(side="left", padx=12, pady=6)

            days_frame = tk.Frame(frame, bg=C_WHITE)
            days_frame.pack(padx=6, pady=6)

            def render_cal():
                for w in days_frame.winfo_children(): w.destroy()
                y2, m2 = cal_state["year"], cal_state["month"]
                month_lbl.config(text=f"{month_names[m2-1]} {y2}")
                import calendar
                for i, d in enumerate(["Lu","Ma","Mi","Ju","Vi","Sá","Do"]):
                    tk.Label(days_frame, text=d, bg=C_NAVY, fg=C_WHITE,
                             font=("Segoe UI",9,"bold"), width=3).grid(row=0,column=i,padx=1,pady=1)
                first_day = calendar.monthrange(y2, m2)[0]
                days_in_month = calendar.monthrange(y2, m2)[1]
                r, c = 1, first_day
                for day in range(1, days_in_month+1):
                    d_obj = date(y2, m2, day)
                    is_today = d_obj == date.today()
                    bg = C_GOLD if is_today else C_WHITE
                    fg = C_WHITE if is_today else "#1a1a2e"
                    def pick(d=d_obj, t=top, v=var):
                        v.set(d.strftime("%d/%m/%Y"))
                        t.destroy()
                    btn = tk.Button(days_frame, text=str(day),
                                   bg=bg, fg=fg,
                                   font=("Segoe UI", 9),
                                   relief="flat", width=3,
                                   cursor="hand2", command=pick)
                    btn.grid(row=r, column=c, padx=1, pady=1, ipady=3)
                    btn.bind("<Enter>", lambda e, b=btn, ib=is_today:
                             b.config(bg=C_GOLD_LT if not ib else C_GOLD))
                    btn.bind("<Leave>", lambda e, b=btn, ob=bg:
                             b.config(bg=ob))
                    c += 1
                    if c > 6: c = 0; r += 1

            def prev_m():
                if cal_state["month"] == 1:
                    cal_state["month"] = 12; cal_state["year"] -= 1
                else:
                    cal_state["month"] -= 1
                render_cal()

            def next_m():
                if cal_state["month"] == 12:
                    cal_state["month"] = 1; cal_state["year"] += 1
                else:
                    cal_state["month"] += 1
                render_cal()

            tk.Button(hdr_f, text="◀", bg=C_NAVY, fg=C_WHITE,
                      font=("Segoe UI",10), relief="flat", cursor="hand2",
                      command=prev_m).pack(side="right", padx=2)
            tk.Button(hdr_f, text="▶", bg=C_NAVY, fg=C_WHITE,
                      font=("Segoe UI",10), relief="flat", cursor="hand2",
                      command=next_m).pack(side="right")

            render_cal()
            top.focus_set()
            top.bind("<FocusOut>", lambda e: top.destroy() if top.winfo_exists() else None)

        # ═══ SECCIÓN 1: Datos del Solicitante ════
        section_header(card, "👤", "DATOS DEL SOLICITANTE")

        field_label(card, "Nombre del Estudiante:")
        v_nombre, _ = entry_field(card, "Nombre completo del estudiante")

        field_label(card, "NIE:")
        v_nie, _ = entry_field(card, "Número de NIE")

        field_label(card, "Grado / Sección:")
        v_grado, _ = entry_field(card, "Grado y sección (ej: 2° General A)")

        # ═══ SECCIÓN 2: Información del Material ═
        section_header(card, "📚", "INFORMACIÓN DEL MATERIAL", "#1a7d5c")

        field_label(card, "Título del Libro:")
        v_titulo, _ = entry_field(card, var=tk.StringVar(value=titulo),
                                  readonly=True, fg_color="#1565c0")

        field_label(card, "Autor:")
        v_autor, _ = entry_field(card, var=tk.StringVar(value=autor if autor else "—"),
                                 readonly=True)

        field_label(card, "Código:")
        v_codigo, _ = entry_field(card, var=tk.StringVar(value=codigo),
                                  readonly=True)

        field_label(card, "Estado del libro al recibir:")
        v_estado = combo_field(card, ["Bueno", "Regular", "Malo", "Nuevo"])

        # ═══ SECCIÓN 3: Plazo de Entrega ══════════
        section_header(card, "🗓", "PLAZO DE ENTREGA", "#c0392b")

        hoy = date.today()
        devolucion = hoy + timedelta(days=3)

        fechas_row = tk.Frame(card, bg=C_WHITE)
        fechas_row.pack(fill="x", padx=30, pady=(0,4))

        lf2 = tk.Frame(fechas_row, bg=C_WHITE)
        lf2.pack(side="left", fill="x", expand=True, padx=(0,10))
        tk.Label(lf2, text="Fecha de Préstamo:",
                 bg=C_WHITE, fg="#333",
                 font=("Segoe UI", 12, "bold")).pack(anchor="w", pady=(10,2))
        v_fecha_prestamo = make_date_field(lf2, hoy)

        rf2 = tk.Frame(fechas_row, bg=C_WHITE)
        rf2.pack(side="left", fill="x", expand=True)
        tk.Label(rf2, text="Fecha de Devolución:",
                 bg=C_WHITE, fg="#333",
                 font=("Segoe UI", 12, "bold")).pack(anchor="w", pady=(10,2))
        v_fecha_devolucion = make_date_field(rf2, devolucion)

        # ═══ Advertencia ═══════════════════════════
        adv = tk.Frame(card, bg="#fff8e1",
                       highlightbackground="#f9a825", highlightthickness=1)
        adv.pack(fill="x", padx=30, pady=(18,10))
        tk.Label(adv,
                 text="⚠  Al firmar este préstamo, el estudiante se compromete a cuidar el libro y devolverlo "
                      "en la fecha establecida. En caso de pérdida, deberá reponer el material.",
                 bg="#fff8e1", fg="#7d5c00",
                 font=("Segoe UI", 11),
                 justify="left").pack(anchor="w", padx=14, pady=10)

        # ═══ Botones ════════════════════════════════
        tk.Frame(card, bg="#e0e4ec", height=1).pack(fill="x", padx=30, pady=(10,0))
        btn_row = tk.Frame(card, bg=C_WHITE)
        btn_row.pack(fill="x", padx=30, pady=18)

        def guardar():
            nombre = v_nombre.get().strip()
            nie    = v_nie.get().strip()
            grado  = v_grado.get().strip()
            ph_nombre = "Nombre completo del estudiante"
            ph_nie    = "Número de NIE"
            ph_grado  = "Grado y sección (ej: 2° General A)"
            if not nombre or nombre == ph_nombre:
                messagebox.showwarning("Campo requerido","Por favor ingresa el nombre del estudiante.")
                return
            if not nie or nie == ph_nie:
                messagebox.showwarning("Campo requerido","Por favor ingresa el NIE del estudiante.")
                return
            if not grado or grado == ph_grado:
                messagebox.showwarning("Campo requerido","Por favor ingresa el grado y sección.")
                return

            # Descontar disponible
            self._disponibles[codigo] = self._disponibles.get(codigo, cantidad) - 1

            # Registrar préstamo
            prestamo = {
                "nombre": nombre,
                "nie": nie,
                "grado": grado,
                "codigo": codigo,
                "titulo": titulo,
                "autor": autor,
                "estado_recibido": v_estado.get(),
                "fecha_prestamo": v_fecha_prestamo.get(),
                "fecha_devolucion": v_fecha_devolucion.get(),
                "devuelto": False,
            }
            self._prestamos.append(prestamo)
            self._save_prestamo(prestamo)
            self._save_disponible(codigo)
            messagebox.showinfo("Registro guardado",
                "Prestamo registrado correctamente para " + nombre + ".")
            self._show_detalle(row, from_search)

        def cancelar():
            self._show_detalle(row, from_search)

        btn_guardar = tk.Button(btn_row, text="✔  GUARDAR REGISTRO",
                                bg="#2e7d32", fg=C_WHITE,
                                font=("Segoe UI", 13, "bold"),
                                relief="flat", bd=0,
                                activebackground="#1b5e20",
                                activeforeground=C_WHITE,
                                cursor="hand2",
                                padx=20, pady=14,
                                command=guardar)
        btn_guardar.pack(side="left", fill="x", expand=True, padx=(0,8))
        btn_guardar.bind("<Enter>", lambda e: btn_guardar.config(bg="#1b5e20"))
        btn_guardar.bind("<Leave>", lambda e: btn_guardar.config(bg="#2e7d32"))

        btn_cancelar = tk.Button(btn_row, text="✖  CANCELAR",
                                 bg="#c0392b", fg=C_WHITE,
                                 font=("Segoe UI", 13, "bold"),
                                 relief="flat", bd=0,
                                 activebackground="#922b21",
                                 activeforeground=C_WHITE,
                                 cursor="hand2",
                                 padx=20, pady=14,
                                 command=cancelar)
        btn_cancelar.pack(side="left", fill="x", expand=True, padx=(8,0))
        btn_cancelar.bind("<Enter>", lambda e: btn_cancelar.config(bg="#922b21"))
        btn_cancelar.bind("<Leave>", lambda e: btn_cancelar.config(bg="#c0392b"))

        tk.Frame(card, bg=C_BG, height=20).pack()  # padding inferior

    # ── INVENTARIO ────────────────────────────
    def _all_books(self):
        """Devuelve INVENTARIO base + libros importados por el usuario."""
        return list(INVENTARIO) + list(self._libros_extra)

    def _show_inventario(self):
        self._clear()
        all_books = self._all_books()
        page=tk.Frame(self.content,bg=C_BG)
        page.pack(fill="both",expand=True)

        hdr=tk.Frame(page,bg=C_BG)
        hdr.pack(fill="x",padx=20,pady=(18,4))

        # Título + contador
        left_hdr = tk.Frame(hdr, bg=C_BG)
        left_hdr.pack(side="left", fill="y")
        tk.Label(left_hdr,text="INVENTARIO DE LIBROS",bg=C_BG,fg=C_NAVY,
                 font=("Segoe UI",16,"bold")).pack(side="left")
        base_txt = f"   {len(INVENTARIO)} base  +  {len(self._libros_extra)} importados  =  {len(all_books)} total"
        tk.Label(left_hdr,text=base_txt,bg=C_BG,fg=C_TEXT_GRAY,
                 font=("Segoe UI",11)).pack(side="left",pady=(4,0))

        # Botones derecha
        btn_exp = tk.Button(hdr, text="📤  Exportar",
                            bg="#2e7d32", fg=C_WHITE,
                            font=("Segoe UI",10,"bold"),
                            relief="flat", bd=0,
                            activebackground="#1b5e20",
                            cursor="hand2", padx=12, pady=7,
                            command=self._exportar_excel)
        btn_exp.pack(side="right", padx=(4,0))
        btn_exp.bind("<Enter>", lambda e: btn_exp.config(bg="#1b5e20"))
        btn_exp.bind("<Leave>", lambda e: btn_exp.config(bg="#2e7d32"))

        btn_imp = tk.Button(hdr, text="📥  Importar",
                            bg=C_NAVY, fg=C_WHITE,
                            font=("Segoe UI",10,"bold"),
                            relief="flat", bd=0,
                            activebackground="#243358",
                            cursor="hand2", padx=12, pady=7,
                            command=self._importar_excel)
        btn_imp.pack(side="right", padx=(4,0))
        btn_imp.bind("<Enter>", lambda e: btn_imp.config(bg="#243358"))
        btn_imp.bind("<Leave>", lambda e: btn_imp.config(bg=C_NAVY))

        # Barra búsqueda inventario
        inv_search_frame = tk.Frame(hdr, bg="#d8dce6",
                                    highlightthickness=0)
        inv_search_frame.pack(side="right", padx=(0,12))
        inv_search_inner = tk.Frame(inv_search_frame, bg=C_WHITE)
        inv_search_inner.pack(padx=1, pady=1)
        tk.Label(inv_search_inner, text="🔍", bg=C_WHITE,
                 font=("Segoe UI",11)).pack(side="left", padx=(8,2))
        inv_sv = tk.StringVar()
        inv_ent = tk.Entry(inv_search_inner, textvariable=inv_sv,
                           font=("Segoe UI",11),
                           bg=C_WHITE, fg="#333",
                           insertbackground=C_NAVY,
                           relief="flat", bd=0, width=22)
        inv_ent.pack(side="left", ipady=6, padx=(0,6))
        inv_ent.insert(0, "Buscar en inventario...")
        inv_ent.config(fg=C_TEXT_GRAY)

        def inv_fi(e):
            if inv_ent.get()=="Buscar en inventario...":
                inv_ent.delete(0,"end"); inv_ent.config(fg="#333")
        def inv_fo(e):
            if not inv_ent.get().strip():
                inv_ent.insert(0,"Buscar en inventario..."); inv_ent.config(fg=C_TEXT_GRAY)

        inv_ent.bind("<FocusIn>", inv_fi)
        inv_ent.bind("<FocusOut>", inv_fo)

        tk.Frame(page,bg=C_GOLD,height=2).pack(fill="x",padx=20,pady=(0,8))
        tf=tk.Frame(page,bg=C_BG)
        tf.pack(fill="both",expand=True,padx=20,pady=(0,14))

        # Filtrar tabla en vivo
        def inv_filter(*_):
            q=inv_sv.get().strip().lower()
            if not q or q=="buscar en inventario...":
                filtered=all_books
            else:
                filtered=[r for r in all_books if q in r[0].lower() or q in r[1].lower()
                          or q in r[2].lower() or q in r[3].lower() or q in r[4].lower()]
            for w in tf.winfo_children(): w.destroy()
            self._render_table(tf, filtered)

        inv_sv.trace_add("write", inv_filter)
        self._render_table(tf, all_books)

    # ── EDITAR LIBRO ─────────────────────────
    def _show_editar_libro(self, row, from_search=False):
        """Muestra formulario para editar los datos de un libro."""
        self._clear()
        codigo,titulo,autor,editorial,pais,precio,cantidad,total = row
        # Determinar si es libro base (no editable en BD) o importado
        es_importado = any(r[0]==codigo for r in self._libros_extra)

        outer = tk.Frame(self.content, bg=C_BG)
        outer.pack(fill="both", expand=True)
        cs = tk.Canvas(outer, bg=C_BG, highlightthickness=0)
        vsb = ttk.Scrollbar(outer, orient="vertical", command=cs.yview)
        cs.configure(yscrollcommand=vsb.set)
        vsb.pack(side="right", fill="y")
        cs.pack(side="left", fill="both", expand=True)
        page = tk.Frame(cs, bg=C_BG)
        wid = cs.create_window((0,0), window=page, anchor="nw")
        page.bind("<Configure>", lambda e: cs.configure(scrollregion=cs.bbox("all")))
        cs.bind("<Configure>", lambda e: cs.itemconfig(wid, width=e.width))
        cs.bind_all("<MouseWheel>", lambda e: cs.yview_scroll(int(-1*(e.delta/120)),"units"))

        card = tk.Frame(page, bg=C_WHITE,
                        highlightbackground="#d0d4dc", highlightthickness=1)
        card.pack(fill="both", expand=True, padx=30, pady=20)

        # Encabezado
        tk.Label(card, text="EDITAR LIBRO",
                 bg=C_WHITE, fg=C_NAVY,
                 font=("Georgia",18,"bold")).pack(pady=(24,2))
        tk.Label(card, text="Modifica los campos y presiona Guardar cambios",
                 bg=C_WHITE, fg=C_TEXT_GRAY,
                 font=("Segoe UI",10,"italic")).pack()
        tk.Frame(card, bg=C_GOLD, height=2).pack(fill="x", padx=40, pady=(10,20))

        if not es_importado:
            tk.Label(card,
                     text="Este libro es del inventario base. Solo puede editar Precio y Cantidad.",
                     bg="#fff8e1", fg="#7d5c00",
                     font=("Segoe UI",10),
                     justify="left").pack(fill="x", padx=30, pady=(0,14), ipady=8)
        fields_frame = tk.Frame(card, bg=C_WHITE)
        fields_frame.pack(fill="x", padx=30, pady=(0,10))

        def make_field(parent, label, default, readonly=False, fg_color="#1a1a2e"):
            f = tk.Frame(parent, bg=C_WHITE)
            f.pack(fill="x", pady=6)
            tk.Label(f, text=label, bg=C_WHITE, fg="#555",
                     font=("Segoe UI",11,"bold"), anchor="w").pack(anchor="w")
            var = tk.StringVar(value=str(default) if default else "")
            frm = tk.Frame(f, bg="#e8edf5",
                           highlightbackground="#ccd0dc", highlightthickness=1)
            frm.pack(fill="x")
            state = "readonly" if readonly else "normal"
            ent = tk.Entry(frm, textvariable=var,
                           font=("Segoe UI",12),
                           bg="#f0f4fa" if readonly else C_WHITE,
                           fg=fg_color,
                           readonlybackground="#f0f4fa",
                           relief="flat", bd=8, state=state)
            ent.pack(fill="x", ipady=5)
            return var

        # Campos — readonly para libros base excepto precio y cantidad
        lock = not es_importado
        v_codigo    = make_field(fields_frame, "Código",    codigo,    readonly=True,  fg_color="#1565c0")
        v_titulo    = make_field(fields_frame, "Título",    titulo,    readonly=lock)
        v_autor     = make_field(fields_frame, "Autor",     autor,     readonly=lock)
        v_editorial = make_field(fields_frame, "Editorial", editorial, readonly=lock)
        v_pais      = make_field(fields_frame, "País",      pais,      readonly=lock)
        v_precio    = make_field(fields_frame, "Precio",    precio,    readonly=False)
        v_cantidad  = make_field(fields_frame, "Cantidad",  cantidad,  readonly=False)
        v_total     = make_field(fields_frame, "Total",     total,     readonly=lock)

        # Botones
        tk.Frame(card, bg="#e0e4ec", height=1).pack(fill="x", padx=30, pady=(14,0))
        btn_row = tk.Frame(card, bg=C_WHITE)
        btn_row.pack(pady=18)

        def guardar_cambios():
            try:
                new_cant = int(float(v_cantidad.get().strip()))
            except:
                messagebox.showwarning("Valor inválido","La cantidad debe ser un número entero.")
                return

            new_precio    = v_precio.get().strip()
            new_titulo    = v_titulo.get().strip()
            new_autor     = v_autor.get().strip()
            new_editorial = v_editorial.get().strip()
            new_pais      = v_pais.get().strip()
            new_total     = v_total.get().strip()

            if not new_titulo:
                messagebox.showwarning("Campo requerido","El título no puede estar vacío.")
                return

            new_row = (codigo, new_titulo, new_autor, new_editorial,
                       new_pais, new_precio, new_cant, new_total)

            if es_importado:
                # Actualizar en BD libros_extra
                try:
                    con = sqlite3.connect(DB_FILE)
                    cur = con.cursor()
                    cur.execute("""UPDATE libros_extra
                                   SET titulo=?,autor=?,editorial=?,pais=?,
                                       precio=?,cantidad=?,total=?
                                   WHERE codigo=?""",
                                (new_titulo,new_autor,new_editorial,new_pais,
                                 new_precio,new_cant,new_total,codigo))
                    con.commit()
                    con.close()
                    # Actualizar en memoria
                    for i,r in enumerate(self._libros_extra):
                        if r[0]==codigo:
                            self._libros_extra[i]=new_row; break
                except Exception as e:
                    messagebox.showerror("Error BD",f"No se pudo guardar:\n{e}"); return
            # Actualizar disponibles (ambos casos)
            self._disponibles[codigo] = new_cant
            self._save_disponible(codigo)

            messagebox.showinfo("Guardado","Los cambios han sido guardados correctamente.")
            self._show_detalle(new_row, from_search)

        btn_g = tk.Button(btn_row, text="💾  Guardar cambios",
                          bg="#2e7d32", fg=C_WHITE,
                          font=("Segoe UI",12,"bold"),
                          relief="flat", bd=0,
                          activebackground="#1b5e20",
                          cursor="hand2", padx=24, pady=12,
                          command=guardar_cambios)
        btn_g.pack(side="left", padx=10)
        btn_g.bind("<Enter>", lambda e: btn_g.config(bg="#1b5e20"))
        btn_g.bind("<Leave>", lambda e: btn_g.config(bg="#2e7d32"))

        btn_c = tk.Button(btn_row, text="✖  Cancelar",
                          bg="#c0392b", fg=C_WHITE,
                          font=("Segoe UI",12,"bold"),
                          relief="flat", bd=0,
                          activebackground="#922b21",
                          cursor="hand2", padx=24, pady=12,
                          command=lambda: self._show_detalle(row, from_search))
        btn_c.pack(side="left", padx=10)
        btn_c.bind("<Enter>", lambda e: btn_c.config(bg="#922b21"))
        btn_c.bind("<Leave>", lambda e: btn_c.config(bg="#c0392b"))

        tk.Frame(card, bg=C_BG, height=20).pack()

    # ── EXPORTAR EXCEL ────────────────────────
    def _exportar_excel(self):
        """Exporta todo el inventario (base + importados) a un archivo Excel."""
        if not _HAS_OPENPYXL:
            messagebox.showerror("Dependencia faltante",
                "Para exportar Excel necesitas instalar openpyxl:\n\n"
                "   pip install openpyxl")
            return

        path = filedialog.asksaveasfilename(
            title="Guardar inventario como Excel",
            defaultextension=".xlsx",
            initialfile="Inventario_Biblioteca.xlsx",
            filetypes=[("Excel", "*.xlsx"), ("Todos", "*.*")]
        )
        if not path: return

        try:
            wb = openpyxl.Workbook()
            ws = wb.active
            ws.title = "Inventario"

            # Estilos de encabezado
            from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
            hdr_font  = Font(bold=True, color="FFFFFF", size=11)
            hdr_fill  = PatternFill("solid", fgColor="1a2744")
            hdr_align = Alignment(horizontal="center", vertical="center")
            thin = Side(style="thin", color="CCCCCC")
            border = Border(left=thin, right=thin, top=thin, bottom=thin)

            headers = ["CÓDIGO","TITULO","AUTOR","EDITORIAL","PAIS","PRECIO","CANTIDAD","TOTAL"]
            col_widths = [22, 45, 28, 22, 16, 10, 12, 12]

            for ci, (h, w) in enumerate(zip(headers, col_widths), 1):
                cell = ws.cell(row=1, column=ci, value=h)
                cell.font  = hdr_font
                cell.fill  = hdr_fill
                cell.alignment = hdr_align
                cell.border = border
                ws.column_dimensions[cell.column_letter].width = w

            ws.row_dimensions[1].height = 22

            # Estilos de filas
            fill_odd  = PatternFill("solid", fgColor="F0F3F8")
            fill_even = PatternFill("solid", fgColor="FFFFFF")
            data_align = Alignment(vertical="center")

            all_books = self._all_books()
            for ri, book in enumerate(all_books, 2):
                fill = fill_odd if ri % 2 == 0 else fill_even
                for ci, val in enumerate(book, 1):
                    cell = ws.cell(row=ri, column=ci, value=val)
                    cell.fill      = fill
                    cell.border    = border
                    cell.alignment = data_align
                ws.row_dimensions[ri].height = 16

            # Freeze header
            ws.freeze_panes = "A2"

            wb.save(path)
            messagebox.showinfo("Exportación exitosa",
                f"Inventario exportado correctamente.\n\n"
                f"  {len(all_books)} libros guardados en:\n  {path}")
        except Exception as e:
            messagebox.showerror("Error al exportar", f"No se pudo guardar el archivo:\n{e}")

    # ── IMPORTAR EXCEL ───────────────────────
    def _importar_excel(self):
        """Abre diálogo, valida y carga libros desde Excel a la BD."""
        if not _HAS_OPENPYXL:
            messagebox.showerror("Dependencia faltante",
                "Para importar Excel necesitas instalar openpyxl:\n\n"
                "   pip install openpyxl\n\nEjecuta ese comando y reinicia el programa.")
            return

        # ── Instrucciones al usuario ─────────
        instrucciones = (
            "FORMATO REQUERIDO DEL ARCHIVO EXCEL\n"
            "━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━\n\n"
            "El archivo debe tener exactamente estas columnas\n"
            "en la primera fila con datos (encabezado):\n\n"
            "  CÓDIGO | TITULO | AUTOR | EDITORIAL | PAIS | PRECIO | CANTIDAD | TOTAL\n\n"
            "• Las celdas vacías (autor, precio, etc.) son permitidas.\n"
            "• CÓDIGO y TITULO son obligatorios en cada fila.\n"
            "• El precio puede ser número (ej: 5) o texto (ej: $5.00).\n"
            "• CANTIDAD debe ser un número entero.\n"
            "• No incluir filas vacías entre los datos.\n\n"
            "¿Deseas continuar y seleccionar el archivo?"
        )
        if not messagebox.askokcancel("Instrucciones de importación", instrucciones):
            return

        path = filedialog.askopenfilename(
            title="Seleccionar archivo Excel",
            filetypes=[("Archivos Excel", "*.xlsx *.xlsm"), ("Todos", "*.*")]
        )
        if not path:
            return

        # ── Parsear el archivo ───────────────
        def clean(v):
            if v is None: return ""
            s = str(v).strip()
            if s in ("None","nan","_","--","---","------",".------",".-----","-------"): return ""
            return s

        def parse_money(v):
            if v is None: return ""
            s = str(v).replace("$","").replace(",","").strip()
            try: return f"${float(s):.2f}"
            except: return clean(v)

        def parse_int(v):
            if v is None: return 0
            try: return int(float(str(v)))
            except: return 0

        try:
            wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
            ws = wb.active
            rows = list(ws.iter_rows(values_only=True))
        except Exception as e:
            messagebox.showerror("Error al abrir", f"No se pudo abrir el archivo:\n{e}")
            return

        # Buscar fila de encabezado (contiene "TITULO" o "CÓDIGO")
        header_row = None
        header_idx = -1
        for i, row in enumerate(rows):
            cells = [str(c).strip().upper() if c else "" for c in row]
            if "TITULO" in cells or "TÍTULO" in cells or "CODIGO" in cells or "CÓDIGO" in cells:
                header_row = cells
                header_idx = i
                break

        if header_row is None:
            messagebox.showerror("Error de formato",
                "No se encontró la fila de encabezado.\n"
                "Asegúrate de que el archivo tenga las columnas:\n"
                "CÓDIGO, TITULO, AUTOR, EDITORIAL, PAIS, PRECIO, CANTIDAD, TOTAL")
            return

        # Mapear columnas por nombre
        def col_idx(names):
            for name in names:
                for i, h in enumerate(header_row):
                    if h == name.upper():
                        return i
            return None

        i_cod  = col_idx(["CÓDIGO","CODIGO"])
        i_tit  = col_idx(["TITULO","TÍTULO"])
        i_aut  = col_idx(["AUTOR"])
        i_edit = col_idx(["EDITORIAL"])
        i_pais = col_idx(["PAIS","PAÍS"])
        i_prec = col_idx(["PRECIO"])
        i_cant = col_idx(["CANTIDAD"])
        i_tot  = col_idx(["TOTAL"])

        if i_cod is None or i_tit is None:
            messagebox.showerror("Error de formato",
                "No se encontraron las columnas CÓDIGO y TITULO.\n"
                "Verifica que el encabezado del Excel sea correcto.")
            return

        # Leer filas de datos
        nuevos = []
        errores = 0
        for row in rows[header_idx+1:]:
            if all(c is None for c in row): continue
            codigo = clean(row[i_cod]) if i_cod < len(row) else ""
            titulo = clean(row[i_tit]) if i_tit < len(row) else ""
            if not codigo or not titulo: errores += 1; continue
            autor     = clean(row[i_aut])  if i_aut  is not None and i_aut  < len(row) else ""
            editorial = clean(row[i_edit]) if i_edit is not None and i_edit < len(row) else ""
            pais      = clean(row[i_pais]) if i_pais is not None and i_pais < len(row) else ""
            precio    = parse_money(row[i_prec]) if i_prec is not None and i_prec < len(row) else ""
            cantidad  = parse_int(row[i_cant])   if i_cant is not None and i_cant < len(row) else 0
            total_v   = parse_money(row[i_tot])  if i_tot  is not None and i_tot  < len(row) else ""
            nuevos.append((codigo,titulo,autor,editorial,pais,precio,cantidad,total_v))

        if not nuevos:
            messagebox.showwarning("Sin datos",
                "No se encontraron filas válidas en el archivo.\n"
                "Revisa que las celdas de CÓDIGO y TITULO no estén vacías.")
            return

        # ── Guardar en BD ────────────────────
        try:
            con = sqlite3.connect(DB_FILE)
            cur = con.cursor()
            cur.executemany("""
                INSERT INTO libros_extra (codigo,titulo,autor,editorial,pais,precio,cantidad,total)
                VALUES (?,?,?,?,?,?,?,?)
            """, nuevos)
            # Guardar disponibles para los nuevos libros
            cur.executemany("""
                INSERT INTO disponibles (codigo, cantidad) VALUES (?,?)
                ON CONFLICT(codigo) DO NOTHING
            """, [(r[0], r[6]) for r in nuevos])
            con.commit()
            con.close()
        except Exception as e:
            messagebox.showerror("Error BD", f"No se pudo guardar en la base de datos:\n{e}")
            return

        # Actualizar memoria
        for entry in nuevos:
            self._libros_extra.append(entry)
            if entry[0] not in self._disponibles:
                self._disponibles[entry[0]] = entry[6]

        msg = f"✔ Importación exitosa\n\n"
        msg += f"  {len(nuevos)} libros importados correctamente.\n"
        if errores:
            msg += f"  {errores} filas omitidas (CÓDIGO o TITULO vacíos)."
        messagebox.showinfo("Importación completada", msg)
        self._show_inventario()

    # ── PRESTAMOS ─────────────────────────────
    def _show_prestamos(self):
        self._active.set("PRESTAMOS"); self._nav_hi("PRESTAMOS")
        self._clear()
        page = tk.Frame(self.content, bg=C_BG)
        page.pack(fill="both", expand=True, padx=0, pady=0)

        # Encabezado
        hdr = tk.Frame(page, bg=C_BG)
        hdr.pack(fill="x", padx=20, pady=(18,4))
        tk.Label(hdr, text="REGISTRO DE PRÉSTAMOS", bg=C_BG, fg=C_NAVY,
                 font=("Segoe UI",16,"bold")).pack(side="left")
        total_act = sum(1 for p in self._prestamos if not p["devuelto"])
        tk.Label(hdr, text=f"   {total_act} activos  /  {len(self._prestamos)} total",
                 bg=C_BG, fg=C_TEXT_GRAY,
                 font=("Segoe UI",11)).pack(side="left", pady=(4,0))
        # Indicación doble clic — ENCIMA de la línea dorada
        tk.Label(page, text="  Doble clic en un registro para ver su detalle",
                 bg=C_BG, fg=C_TEXT_GRAY,
                 font=("Segoe UI",9,"italic")).pack(anchor="w", padx=20, pady=(0,2))

        tk.Frame(page, bg=C_GOLD, height=2).pack(fill="x", padx=20, pady=(0,0))

        if not self._prestamos:
            tk.Label(page, text="No hay préstamos registrados aún.",
                     bg=C_BG, fg=C_TEXT_GRAY,
                     font=("Segoe UI",12,"italic")).pack(pady=60)
            return

        # Tabla de préstamos — pantalla completa sin márgenes
        cols = ("N°","Nombre Estudiante","NIE","Grado","Título del Libro",
                "F. Préstamo","F. Devolución","Estado libro","Devuelto")
        widths = (40, 200, 100, 120, 240, 100, 100, 100, 80)

        wrap = tk.Frame(page, bg=C_BG)
        wrap.pack(fill="both", expand=True, padx=0, pady=0)

        tv = ttk.Treeview(wrap, columns=cols, show="headings", selectmode="browse")
        vsb = ttk.Scrollbar(wrap, orient="vertical", command=tv.yview,
                            style="Vertical.TScrollbar")
        tv.configure(yscrollcommand=vsb.set)
        vsb.pack(side="right", fill="y")
        tv.pack(side="left", fill="both", expand=True)

        for col, w in zip(cols, widths):
            tv.heading(col, text=col, anchor="center")
            tv.column(col, width=w, minwidth=w, anchor="center",
                      stretch=(col == "Título del Libro"))

        tv.tag_configure("activo",  background="#e8f5e9", foreground="#1b5e20")
        tv.tag_configure("devuelto",background="#f5f5f5", foreground="#888")

        prest_iids = {}
        for i, p in enumerate(self._prestamos, 1):
            tag = "devuelto" if p["devuelto"] else "activo"
            estado_d = "✔ Devuelto" if p["devuelto"] else "Activo"
            iid = tv.insert("", "end", tags=(tag,),
                            values=(i, p["nombre"], p["nie"], p["grado"],
                                    p["titulo"], p["fecha_prestamo"],
                                    p["fecha_devolucion"], p["estado_recibido"],
                                    estado_d))
            prest_iids[iid] = i - 1

        def on_dbl(e):
            sel = tv.selection()
            if not sel: return
            idx = prest_iids.get(sel[0])
            if idx is not None:
                self._show_detalle_prestamo(idx)

        tv.bind("<Double-1>", on_dbl)

    # ── DETALLE DE PRÉSTAMO ───────────────────
    def _show_detalle_prestamo(self, idx):
        p = self._prestamos[idx]
        self._clear()
        page = tk.Frame(self.content, bg=C_BG)
        page.pack(fill="both", expand=True, padx=30, pady=20)

        card = tk.Frame(page, bg=C_WHITE,
                        highlightbackground="#d0d4dc", highlightthickness=1)
        card.pack(fill="both", expand=True)

        tk.Label(card, text="DETALLE DEL PRÉSTAMO",
                 bg=C_WHITE, fg=C_NAVY,
                 font=("Georgia",18,"bold")).pack(pady=(24,4))
        tk.Frame(card, bg=C_GOLD, height=2).pack(fill="x", padx=40, pady=(0,18))

        info_f = tk.Frame(card, bg=C_WHITE)
        info_f.pack(fill="both", expand=True, padx=40, pady=10)

        def row_info(lbl, val):
            rf = tk.Frame(info_f, bg=C_WHITE)
            rf.pack(anchor="w", pady=5, fill="x")
            tk.Label(rf, text=f"{lbl}:", bg=C_WHITE, fg="#555",
                     font=("Segoe UI",12,"bold"), width=20, anchor="w").pack(side="left")
            tk.Label(rf, text=str(val) if val else "—",
                     bg=C_WHITE, fg="#1a1a2e",
                     font=("Segoe UI",12), anchor="w").pack(side="left")

        row_info("Estudiante",      p["nombre"])
        row_info("NIE",             p["nie"])
        row_info("Grado / Sección", p["grado"])
        row_info("Libro",           p["titulo"])
        row_info("Autor",           p["autor"])
        row_info("Código",          p["codigo"])
        row_info("Estado recibido", p["estado_recibido"])
        row_info("Fecha préstamo",  p["fecha_prestamo"])
        row_info("Fecha devolución",p["fecha_devolucion"])
        row_info("Estado",          "✔ Devuelto" if p["devuelto"] else "Activo")

        tk.Frame(card, bg="#e0e4ec", height=1).pack(fill="x", padx=30, pady=(14,0))
        btn_row = tk.Frame(card, bg=C_WHITE)
        btn_row.pack(pady=20)

        if not p["devuelto"]:
            def devolver():
                if messagebox.askyesno("Confirmar devolución",
                    f'¿Confirmas la devolución de "{p["titulo"]}" de {p["nombre"]}?'):
                    p["devuelto"] = True
                    self._disponibles[p["codigo"]] = self._disponibles.get(p["codigo"], 0) + 1
                    self._update_prestamo(p)
                    self._save_disponible(p["codigo"])
                    messagebox.showinfo("Devolución registrada",
                        "El libro ha sido devuelto correctamente.")
                    self._show_prestamos()

            btn_dev = tk.Button(btn_row, text="↩  Registrar Devolución",
                                bg="#2e7d32", fg=C_WHITE,
                                font=("Segoe UI",12,"bold"),
                                relief="flat", bd=0,
                                activebackground="#1b5e20",
                                cursor="hand2", padx=22, pady=12,
                                command=devolver)
            btn_dev.pack(side="left", padx=10)
            btn_dev.bind("<Enter>", lambda e: btn_dev.config(bg="#1b5e20"))
            btn_dev.bind("<Leave>", lambda e: btn_dev.config(bg="#2e7d32"))

        # Botón Eliminar (solo si ya fue devuelto)
        if p["devuelto"]:
            def eliminar(i=idx):
                if messagebox.askyesno("Eliminar registro",
                        "¿Estás seguro de que deseas eliminar este registro permanentemente?"):
                    self._delete_prestamo(self._prestamos[i])
                    del self._prestamos[i]
                    messagebox.showinfo("Eliminado", "El registro ha sido eliminado.")
                    self._show_prestamos()
            btn_elim = tk.Button(btn_row, text="🗑  Eliminar Registro",
                                 bg="#7f1d1d", fg=C_WHITE,
                                 font=("Segoe UI",12,"bold"),
                                 relief="flat", bd=0,
                                 activebackground="#450a0a",
                                 cursor="hand2", padx=22, pady=12,
                                 command=eliminar)
            btn_elim.pack(side="left", padx=10)
            btn_elim.bind("<Enter>", lambda e: btn_elim.config(bg="#450a0a"))
            btn_elim.bind("<Leave>", lambda e: btn_elim.config(bg="#7f1d1d"))

        btn_back = tk.Button(btn_row, text="← Regresar a Préstamos",
                             bg=C_GOLD_BTN, fg=C_WHITE,
                             font=("Segoe UI",12,"bold"),
                             relief="flat", bd=0,
                             activebackground=C_GOLD_LT,
                             cursor="hand2", padx=22, pady=12,
                             command=self._show_prestamos)
        btn_back.pack(side="left", padx=10)
        btn_back.bind("<Enter>", lambda e: btn_back.config(bg=C_GOLD_LT))
        btn_back.bind("<Leave>", lambda e: btn_back.config(bg=C_GOLD_BTN))

if __name__=="__main__":
    app=BibliotecaApp()
    app.mainloop()
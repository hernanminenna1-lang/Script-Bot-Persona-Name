import re
import unicodedata
import pandas as pd
from typing import Tuple, List, Dict

# ── CONFIGURACIÓN ─────────────────────────────────────────────────────────────

INPUT_FILE  = r"C:\Users\I539314\OneDrive - SAP SE\Campaign Management\Claude Code\Script Bot Persona Name\input_prospectos.xlsx"
OUTPUT_FILE = r"C:\Users\I539314\OneDrive - SAP SE\Campaign Management\Claude Code\Script Bot Persona Name\output_persona_name.xlsx"

# ── REGLAS DE CLASIFICACIÓN (extraídas de titles_rules.py) ───────────────────

def _fix_encoding(text: str) -> str:
    """Corrige triple-encoding del CRM (latin1 leído como UTF-8 dos veces)."""
    if not text:
        return text
    # Intentar decodificar doble mojibake: encode latin1 -> decode utf-8
    for _ in range(2):
        try:
            fixed = text.encode('latin1').decode('utf-8')
            text = fixed
        except (UnicodeEncodeError, UnicodeDecodeError):
            break
    # Reemplazar ? residuales que quedaron de chars especiales no recuperables
    # Los dejamos como letra sin acento para que el match funcione igual
    return text

reemplazos = {
    'Â': '', 'Â¡': '¡', 'Âª': 'ª', 'Â·': '·', 'Âº': 'º', 'Â¿': '¿',
    'Ã\x81': 'Á', 'Ã\x8d': 'Í', 'Ã\x91': 'Ñ', 'Ã¡': 'á', 'Ã©': 'é',
    'Ã\xad': 'í', 'Ã¬': 'í', 'Ã±': 'ñ', 'Ã³': 'ó', 'Ãº': 'ú', 'Ãš': 'Ú',
    'Ãƒ': 'í', 'Ãƒ³': 'ó', 'Ã"': 'Ó', 'Ã‰': 'É',
    'â€\x9d': '"', 'â€¦': '…', 'â€œ': '"', 'â€˜': ''',
    'â€"': '–', 'â€"': '—', 'â€™': ''',
}

persona_bases = [
    {'base_name': 'SAP Competency Center', 'has_clevel_variant': False, 'keywords': [
        'sap','centro de excelencia','coe','competency center','abap','s/4hana',
        'solman','ariba','ibp','apo','erp','b1','btp']},
    {'base_name': 'Inform. Technology', 'has_clevel_variant': True, 'keywords': [
        'it','ti','sistemas','infraestructura','tecnologia','informatico','devops',
        'cyberseguridad','cloud','digitalizacion','software','sofware','helpdesk',
        'sysadmin','system administrator','ml','mesa de ayuda','help desk',
        'service desk','itsm','itil','active directory','windows server',
        'linux server','vmware','esxi','vcenter','hyper-v','virtualizacion',
        'citrix','redes','red','networking','switching','routing','dns','dhcp',
        'vpn','sd-wan','wifi','wireless','tecnologias','informaticos','informatica',
        'chatbot','cto','cio','T.I.','I.T.','info','systems','technology','tech',
        'T. I.','informacion','information','T.I','programming','system manager',
        'application','programacion','Applications','computer','tencologia',
        'technological','i.t','tecnoloogicos','programador','tenologia',
        'tecnologicas','tecnologica','aplicaciones','computo','tic',
        'chief informato officer','chief information officer','arquitectura',
        'sistema','gerencia tics','tics','soluciones tecnol','inform?tica',
        'tecnologi?a','tecnolog?a','jefe de servicios tecnologicos','servicios tecnologicos',
        'tecnoligia','gtetecnologia','jefedesistemas','gerentedesistemas']},
    {'base_name': 'Digital Marketing', 'has_clevel_variant': False, 'keywords': [
        'marketing digital','seo','sem','ppc','ads','google ads','meta ads',
        'performance marketing','growth','growth marketing','content marketing',
        'email marketing','crm marketing','marketing automation','hubspot',
        'marketo','pardot','ga4','google analytics','tag manager','programmatic',
        'rtb','social media','community manager','conversion rate','a/b testing',
        'optimizacion de conversiones','landing pages','funnels','retargeting',
        'remarketing','media','digital marketing','mkt digital','digital mkt']},
    {'base_name': 'E-Commerce', 'has_clevel_variant': False, 'keywords': [
        'e-commerce','ecommerce','comercio electronico','tienda online','marketplace',
        'shopify','magento','woocommerce','vtex','prestashop','salesforce commerce',
        'pdp','checkout','carrito','merchandising','catalogo','pim','oms',
        'order management','fulfillment','conversion','cro','a/b test',
        'marketplaces manager','pricing','promociones','digital commerce',
        'e commerce','ecomerce','commerce']},
    {'base_name': 'Human Resources | HRIT', 'has_clevel_variant': False, 'keywords': [
        'hrit','hris','sistemas de rrhh','workday','successfactors','sap hcm',
        'sap sf','oracle hcm','peoplesoft','bamboohr','adp','cornerstone',
        'dayforce','kronos','ukg','time & attendance','hr it','h.r i.t','h.r it','hr i.t',
        'hcm especialist','hcm specialist','hxm','hcm','sfsf','successfactors']},
    {'base_name': 'Human Resources | Compensation and Benefits', 'has_clevel_variant': False, 'keywords': [
        'compensacion','beneficios','comp & ben','c&b','rewars','equidad salarial',
        'estructura salarial','bandas salariales','incentivos','bonos','remuneraciones',
        'benefits','benefit','comp','esquema de comisiones','compensaciones',
        'compensation','rewards']},
    {'base_name': 'Human Resources | Payroll', 'has_clevel_variant': False, 'keywords': [
        'nomina','payroll','liquidacion','remuneraciones','planilla','nonima',
        'nonimas','sueldos','salarios','haberes','tss','adp','nominas',
        'n?minas','viaticos','viatico']},
    {'base_name': 'Human Resources | C-Level', 'has_clevel_variant': False, 'keywords': [
        'rh','hr','humanos','humano','huamanos','RR. HH','people','humana',
        'chro','human','cap hum','chief human resources officer','RR. HH.',
        'rr.hh','R.R.H.H.','hhrr','h.r.','h.r','humans','r.h','r.h.',
        'talentohumano','talento humano']},
    {'base_name': 'Human Resources | Generalist', 'has_clevel_variant': False, 'keywords': [
        'rrhh','rr hh','recursos humanos','rec hum','recurso humano',
        'rrh','r.r.h.h']},
    {'base_name': 'Human Resources | Diversity and Inclusions', 'has_clevel_variant': False, 'keywords': [
        'diversidad','inclusion','equidad','dei','de&i','diversity','racismo',
        'racism','belonging','igualdad de oportunidades','genero','lgbt',
        'accesibilidad','culture','cultura','cultural']},
    {'base_name': 'Human Resources | Employee Experience', 'has_clevel_variant': False, 'keywords': [
        'engagement','relations','personas','clima laboral','bienestar','wellbeing',
        'cultura','encuestas','onboarding','offboarding','comunicacion interna',
        'employer branding','personal','relaciones','staff','laboral',
        'chief experience officer']},
    {'base_name': 'Human Resources | Talent Acquisition', 'has_clevel_variant': False, 'keywords': [
        'talent','reclutamiento','seleccion','recruiting','selection','headhunter',
        'sourcer','bolsa de trabajo','recruiter','entrevista','onboarding',
        'employer branding','acquisition','personas','recruitment','talento','talentos',
        'contratacion']},
    {'base_name': 'Data Protection, Privacy & Information Security', 'has_clevel_variant': True, 'keywords': [
        'seguridad informatica','privacidad','ciso','dipo','ciberseguridad',
        'seguridad de la informacion','data security','cybersecurity',
        'proteccion de datos','data protection','privacy officer','security officer',
        'access management','cloud security','cyber','nube','vulnerabilidades',
        'vulnerability','data loss']},
    {'base_name': 'Analytics and Data Warehousing', 'has_clevel_variant': True, 'keywords': [
        'business intelligence','business intellig','inteligencia de negocios','inteligencia de negocio',
        'inteligencia negocio','inteligencia negocios','bi','data science',
        'data y analitica','business analysis','analiticos','analitica',
        'analitica de informacion','analitica de datos','ciencia de datos',
        'cientifico de datos','machine learning','data analyst','bussiness intelligence',
        'visualizacion de datos','dashboard','data warehouse','analytics']},
    {'base_name': 'Finance/Accounting', 'has_clevel_variant': True, 'keywords': [
        'finanzas','contabilidad','accounting','tesoreria','cobranza','pagos',
        'gastos','presupuestal','cobrar','facturacion','impuestos','tax','cobros',
        'finance','fianzas','financieras','financiero','presupuesto','budget',
        'financiera','costos','cost','cfo','credit','credito','presupuestos',
        'contable','contador','contadora','tesorera','liquidaciones','fiscal',
        'valuaciones','tributario','creditos','cobranzas','pagar','fianza',
        'financial','FP&A','portfolio','patrimonial','patrimonio','treasury',
        'revenue','bank','ingresos','treasurer','bursatil','licitacion',
        'licitaciones','cartera','taxes','financiamiento','finazas','microfinanzas',
        'activo','estadistica','financieros','tributaria','tributarios','tributarias',
        'business unit','tesorero','investment','accountant','contabilida',
        'bancarias','inversiones','inversion','contaduria','fondos','expenses',
        'finanza','portofolio','financ','finnantial',
        'planeacion','planificacion','control de gestion','planeamiento',
        'administracion','administrativo','administrativa','gerente administrativo',
        'gerencia administrativa','gte admin','gte de admin','admin y fzas',
        'admin y finanzas','comptroller','finaniciero','finaciero',
        'jefe de control','jefe de control de gestion','jefe de administracion',
        'gerente de administracion','directora de administracion',
        'gerente de oficina general','head of administration',
        'oficina de administracion','gerente de adm','administrative']},
    {'base_name': 'Financial Planning', 'has_clevel_variant': False, 'keywords': [
        'fp&a', 'fp & a', 'fpa', 'fpna',
        'financial planning', 'financial planner', 'financial plannig',
        'planeacion financiera', 'planificacion financiera',
    ]},
    {'base_name': 'Database, Data Management & Information', 'has_clevel_variant': False, 'keywords': [
        'datos','data','metadatos','metadata','sql','nosql','mysql','postgresql',
        'postgres','database','internet','Infrastructure','infraestructura',
        'cloud','backend','informatique','dba']},
    {'base_name': 'Supply Chain Planning', 'has_clevel_variant': False, 'keywords': [
        'planificacion de la cadena','supply','scp','cadenas productivas',
        'planificacion de demanda','demand planning','s&op','snop','ibp',
        'pronostico','forecasting','mrp','mps','drp','aps','replenishment',
        'inventory','production','produccion','sap apo','sap ibp','kinaxis',
        'o9','blue yonder','jda','anaplan','e2open','cpfr','demand planner',
        'supply planner','suministro','sumnistro',
        'cadena de abastecimiento']},
    {'base_name': 'Plant Maintenance', 'has_clevel_variant': False, 'keywords': [
        'planta','mantenimiento','shutdown','cmms','sap pm','maximo','infor eam',
        'emaint','plant','confiabilidad','reliability','rcm','tpm','lubricacion',
        'instrumentacion','reliability engineer','line manager','jefe de linea',
        'factory','almacen','almacenes','stock']},
    {'base_name': 'Procurement/Purchasing', 'has_clevel_variant': True, 'keywords': [
        'compras','procurement','sourcing','abastecimiento','proveedores',
        'abastecimimientos','negociacion','category manager','buyer','comprador',
        'licitacion','purchases','rfq','rfi','rfx','contrataciones','purchase',
        'purchasing','srm','vendor management','supplier','ahorros','spend',
        'ariba','coupa','jaggaer','sap mm','compra','cpo',
        'adquisiciones','acquisitions','abastecimto','abastecimiento',
        'aastecimiento','jefe aastecimiento','jefe de adquisicion','adquisicion',
        'suministros','abast']},
    {'base_name': 'Customer Service', 'has_clevel_variant': False, 'keywords': [
        'cliente','customer','soporte','postventa','call center','contact center',
        'mesa de ayuda','helpdesk','cx','nps','sac','quejas','reclamos',
        'retencion','omnicanal','omnichannel','clientes','client','clients','costumer']},
    {'base_name': 'Legal', 'has_clevel_variant': True, 'keywords': [
        'legal','abogado','juridico','corporate counsel','general counsel','counsel','lawyer',
        'gc','contratos','contrato','propiedad intelectual','pi','litigios','regulatorio',
        'normatividad','secretario corporativo','notaria','legales','abogada',
        'normas','legislacion','normativa']},
    {'base_name': 'Sales', 'has_clevel_variant': True, 'keywords': [
        'ventas','comercial','sales','acount','account','accounts','comericial',
        'kae','preventa','presales','posventa','territory','cuota','quota','venta',
        'pipeline','crm','salesforce','zoho','hubspot','negociacion','hunter',
        'farmer','chief revenue officer','cro','chief sales officer','cso',
        'commercial','comercializacion','demanda','cuentas','cuenta','comercio',
        'comercia','comerciales','ejecutivo comercial','ejecutiva comercial',
        'director comercial','gerente comercial','negocios','gerente de negocios',
        'director de negocios']},
    {'base_name': 'Marketing', 'has_clevel_variant': True, 'keywords': [
        'marketing','marca','brand','branding','mercado','brands','market research',
        'insights','posicionamiento','atl','btl','comunicacion','campanas',
        'patrocinios','lanzamiento','cmo','mkt','mercadeo','product','producto',
        'marketin','mercadotecnia','publicidad','creative']},
    {'base_name': 'Product Development / R&D / Engineering', 'has_clevel_variant': False, 'keywords': [
        'i+d','r&d','investigacion y desarrollo','desarrollo de producto','npi','npd',
        'introduccion de producto','plm','pdm','gestion de requisitos','prototipos',
        'laboratorio','ensayos','materiales','mecatronica','electronica','mecanica',
        'embedded','firmware','hardware','diseno de experimentos','doe','catia',
        'nx','solidworks','ansys','comsol','matlab','simulacion','research scientist',
        'materials','material','I&D','research & development','research and development']},
    {'base_name': 'Digital Transformation & Innovation', 'has_clevel_variant': True, 'keywords': [
        'digital','innovacion','automatizacion','innovation','internet de las cosas',
        'iot','chief digital officer','blockchain','ai','ia','digitales',
        'transformation','web','network','transformacion','inteligencia artificial']},
    {'base_name': 'Compliance/Risk', 'has_clevel_variant': True, 'keywords': [
        'riesgos','riesgo','compliance','cumplimiento','regulatory',
        'Chief Compliance Officer','cco','Chief Risk Officer','cro','risk',
        'etica','regulacion','fraude','cumplimient','complaince','compliancee',
        'cumpliminto','jefe de control','control estrategico']},
    {'base_name': 'Business Development', 'has_clevel_variant': False, 'keywords': [
        'desarrollo de negocios','bd','bdm','alianzas',
        'desarrollo negocio','desarrollo negocios','partnerships',
        'ecosistema','corporate development','desarrollo de negocio',
        'expansion','apertura de mercados','go to market','gtm','licenciamiento',
        'Gerente de Negocio','estrategia comercial','strategic partnerships',
        'hunter','Gerente de productos','nuevos negocios','new business',
        'business manager','business developer']},
    {'base_name': 'Audit', 'has_clevel_variant': True, 'keywords': [
        'auditor','auditoria','audit','auditing','auditora','sox','controller',
        'control de calidad','revisor fiscal','revision fiscal','interventoria',
        'inspection','inspeccion','verificacion','supervision','controlling',
        'monitoreo','contralor','contraloria','control interno','cro',
        'comptroller','subcontralora','subcontralor']},
    {'base_name': 'Product Engineering/Design | C-Level', 'has_clevel_variant': False, 'keywords': [
        'diseno de producto','product design','industrial design','disenador industrial',
        'ingenieria de producto','product engineer','cad','cae','autocad','solidworks',
        'catia','creo','inventor','fmea','dfm','dfa','dfmea','bom','render',
        'maquetas','prototipado','ergonomia','automotive','construction']},
    {'base_name': 'Logistics (Transport/Freight)', 'has_clevel_variant': False, 'keywords': [
        'logistica','transporte','freight','flete','envios','despacho','expedicion',
        'distribucion','3pl','4pl','courier','logistico','flota','ruteo',
        'ultima milla','last mile','importaciones','logisticas','exportaciones',
        'aduanas','customs','forwarder','logistic','incoterms','tms','wms',
        'almacen','bodega','warehouse','inventario','cross docking','construccion',
        'retail','obra','fabrica','obras','procesos','logisitica','logistics',
        'inventarios','inventories','transportation','logist',
        'log?stica','almac?n','almacen y distribucion','distribucion nacional']},
    {'base_name': 'Manufacturing', 'has_clevel_variant': False, 'keywords': [
        'manufactura','fabricacion','produccion','co-manufacturing','textil','taller',
        'jefe de produccion','supervisor de produccion','ingeniero de procesos',
        'process engineer','manufacturing','six sigma','oee','kaizen','gemba',
        'tpm','5s','apqp','ppap','spc','quality','calidad','mes','sap pp',
        'maquinaria','operario','shop floor','empaque','mining']},
    {'base_name': 'Media/Communications/PR', 'has_clevel_variant': False, 'keywords': [
        'comunicaciones','comunicacion','comunication','comunications','prensa',
        'press','comunicadora','comunicador','public relations','relacions publicas',
        'pr','communications','communication','journalist','reporter',
        'columnista','news','telecomunicaciones','telecomunicacion']},
    {'base_name': 'Operations', 'has_clevel_variant': True, 'keywords': [
        'operaciones','operational excellence','operativa','opex','coo','procesos',
        'bpm','lean','six sigma','kaizen','kanban','just in time','jit','oee',
        'mejora continua','operating','operativo','optimizaciones','optimizacion',
        'tecnica','operations','operation','productivity','automation','operacional',
        'ehs','environment health','environment health and safety',
        'health and safety','health safety','cadena de suministro',
        'cadena de suministros','gerente de cadena','deoperaciones',
        'chief supply chain']},
    {'base_name': 'Chief Executive Officer', 'has_clevel_variant': False, 'keywords': [
        'ceo','dueño','propietario','managing','fundador','executive',
        'chairman','presidente','cofundador','founder','owner',
        'board','direccion general','president','founding','fundadora',
        'copropietario','co propietario','gerente general','director general',
        'chief executive','executive officer','executive director',
        'managing director','general manager','country manager',
        'vp','vicepresidente','vicepresident','socio','socia','consulting director',
        'director ejecutivo','directora ejecutiva','gerencia general',
        'asistente de gerencia','director gerente','gte. general','gte general',
        'chief exec officer','chief exec','subgerente','subdirector general',
        'co-director','co director','general director','group director',
        'general mananger','general manager','consejero directivo',
        'rector','rectora','subgerenta','subdirectora general',
        'gerente directora','gte gral','gte. gral','gerenta general','gerenta']},
    {'base_name': 'Shared Services', 'has_clevel_variant': False, 'keywords': [
        'servicios compartidos','shared services','ssc','gbs','global business services',
        'centro de servicios','captive','bpo','outsourcing','torre de proceso',
        'ptp','p2p','procure to pay','otc','order to cash','rtr','record to report',
        'sla','kpi','transicion','migracion de procesos']},
    {'base_name': 'Asset Management (MRO)', 'has_clevel_variant': False, 'keywords': [
        'asset','mro','mantenimiento','repuestos','assets','spares','eam','assett',
        'apm','aset','asett','activos','cmms','maximo','infor eam','sap pm',
        'fiabilidad','reliability','rcm','inspeccion','predictivo',
        'condition monitoring','scada']},
    {'base_name': 'Sustainability', 'has_clevel_variant': True, 'keywords': [
        'sostenibilidad','sustentabilidad','esg','medioambiente','ambiental',
        'huella de carbono','net zero','carbono neutral','rse','csr','hse',
        'salud','reportes esg','gri','sasb','tcfd','economia circular',
        'energias renovables','sustainability','cso','ambientes','environmental','ambiente']},
    {'base_name': 'Human Resources | Learning & Development', 'has_clevel_variant': False, 'keywords': [
        'l&d','aprendizaje','formacion','capacitacion','desarrollo','training',
        'upskilling','reskilling','lms','coaching','mentoring',
        'universidad corporativa','development']},
]

clevel_no = [
    'analista','asistente','ayudante','intern','trainee','pasante','junior',
    'encargado','consultor','ingeniero','supervisor','reprsentante',
    'analyst','auxiliar',
]

clevel_si = [
    'manager','ceo','cfo','jefe','dueño','gerente','coo','cpo','cso','chief',
    'owner','presidente','president','founder','vp','vicepresident','vice',
    'leader','cmo','chro','cio','cto','cdo','director','vicepresidente','socio',
    'cofounder','co-founder','coordinador','lead','cofundador','fundador','senior',
    'superintendente','subgerente','partner','fundadora','subdirector','directora',
    'lider','head','chairman','jefa','coordinadora','coord','gte','dir',
    'administrador','administradora','coordinator','encargado','encargada',
    'executive','jefatura','board','direccion','subdirectora','subdireccion',
    'subdir','subgerencia','responsable',
]

BASE_TO_LOB = {
    'Analytics and Data Warehousing': 'BTP',
    'Asset Management (MRO)': 'F&S',
    'Audit': '',
    'Business Development': 'CX',
    'Chief Executive Officer': 'S4',
    'Compliance/Risk': '',
    'Customer Service': 'CX',
    'Data Protection, Privacy & Information Security': 'BTP',
    'Database, Data Management & Information': 'BTP',
    'Digital Marketing': 'CX',
    'Digital Transformation & Innovation': 'BTP',
    'E-Commerce': 'CX',
    'Finance/Accounting': 'F&S',
    'Financial Planning': 'F&S',
    'Human Resources': 'HCM',
    'Inform. Technology': 'BTP',
    'Legal': '',
    'Logistics (Transport/Freight)': 'DSC',
    'Manufacturing': 'DSC',
    'Marketing': 'CX',
    'Media/Communications/PR': '',
    'Operations': 'DSC',
    'Plant Maintenance': 'DSC',
    'Procurement/Purchasing': 'F&S',
    'Product Development / R&D / Engineering': 'DSC',
    'Product Engineering/Design': 'DSC',
    'SAP Competency Center': 'BTP',
    'Sales': 'CX',
    'Shared Services': '',
    'Supply Chain Planning': 'DSC',
    'Sustainability': 'DSC',
}

BASE_TO_LOB_OVERRIDES = {
    'Audit':                    'F&S',
    'Compliance/Risk':          'F&S',
    'Media/Communications/PR':  'CX',
}

FALLBACK_RULES = [
    (r'rrhh|recursos humanos|seleccion de personal|reclutamiento|jefe de empleos|'
     r'gerente de empleos|empleos|nomina|payroll|liquidacion de sueldos|'
     r'administracion de personal|legales laborales', 'HCM'),
    (r'finanzas|financi|contabilidad|contador|contable|tesoreria|presupuesto|'
     r'control de gestion|controlling|controller|planeamiento financiero|'
     r'planificacion financiera|auditoria|auditor|riesgos|compliance|'
     r'costos|costo|impuestos|impuesto|facturacion|cobranzas|pagos|'
     r'cash|presupuestacion|cuentas por pagar|cuentas por cobrar|'
     r'gerente administrativo|administracion y finanzas|gerente planeamiento', 'F&S'),
    (r'logistica|cadena de suministro|supply chain|almacen|deposito|distribucion|'
     r'produccion|manufactura|planta|operaciones|mantenimiento|ingenieria de planta|'
     r'compras|abastecimiento|procurement|inventario|inventarios|calidad|'
     r'seguridad industrial|medio ambiente|hse|operaciones industriales|'
     r'engineering manager|gerente de operaciones|gerente de produccion|'
     r'gerente de manufactura|gerente de logistica|gerente de calidad', 'DSC'),
    (r'ventas|comercial|venta|sales|canal|clientes|atencion al cliente|'
     r'customer|marketing|comunicaciones|comunicacion|'
     r'desarrollo de negocios|business development|'
     r'jefe canal|gerente comercial|director comercial|'
     r'marketing digital|brand|marca|publicidad', 'CX'),
    (r'sistemas|tecnologia|informatica|it |tecnologias de la informacion|'
     r'infraestructura|desarrollo|desarrollador|developer|programador|'
     r'arquitecto de sistemas|software|cloud|datos|data|analytics|'
     r'project manager|lider de proyecto|jefe de proyecto|gerente de proyecto|'
     r'lider proyect|pm |scrum|agile|devops|aplicaciones|microinformatica|'
     r'system admin|sysadmin|administrador de sistemas|erp|sap basis|'
     r'consultor sap|sap consultant|analista funcional|functional analyst|'
     r'consultor funcional|digital transformation|transformacion digital|'
     r'cto|cio|chief information|chief technology|chief digital', 'BTP'),
    (r'erp|s/4|s4hana|sap fi|sap co|sap mm|sap sd|sap pp|sap qm|sap pm|'
     r'sap wm|sap ewm|consultor sap|sap consultant|analista sap|'
     r'implementacion sap|funcional sap', 'S4'),
]

# ── MOTOR DE CLASIFICACIÓN ────────────────────────────────────────────────────

def _norm(value) -> str:
    if value is None:
        return ""
    text = str(value).lower()
    text = unicodedata.normalize("NFD", text)
    return "".join(c for c in text if unicodedata.category(c) != "Mn")


def _compile(words: List[str]) -> List[re.Pattern]:
    patterns = []
    for w in words:
        if not w:
            continue
        try:
            patterns.append(re.compile(rf"(?<!\w){re.escape(w)}(?!\w)"))
        except re.error:
            pass
    return patterns


def _hit(text: str, patterns: List[re.Pattern]) -> bool:
    return any(p.search(text) for p in patterns)


_clevel_no_pat  = _compile([_norm(w) for w in clevel_no])
_clevel_si_pat  = _compile([_norm(w) for w in clevel_si])
_fallback_pat   = [(re.compile(kw, re.IGNORECASE), lob) for kw, lob in FALLBACK_RULES]

_SPECIAL_CEO = {
    _norm(t) for t in [
        'dueno','owner','propietario','copropietario','co propietario',
        'director','gerente','general','dueño','dueña','diretor',
        'directora','presidenta','presidente','vp','socio','socia',
        'gerencia general','gte. general','gte general',
    ]
}

_EHS_PAT = re.compile(r'(?<!\w)ehs(?!\w)', re.IGNORECASE)
_CDO_PAT = re.compile(r'(?<!\w)cdo(?!\w)', re.IGNORECASE)
_ACCOUNT_MANAGER_PAT = re.compile(r'account\s+manager', re.IGNORECASE)
_DESARROLLO_NEG_PAT = re.compile(r'desarrollo\s+de\s+negocio', re.IGNORECASE)
_SISTEMAS_SAP_PAT = re.compile(r'sistema', re.IGNORECASE)
_SFSF_PAT = re.compile(r'successfactors|success\s+factors|sfsf', re.IGNORECASE)
_HR_MAIN_PAT = re.compile(
    r'(?<!\w)(?:rrhh|rr\.hh|rr hh|r\.r\.h\.h|recursos humanos|recurso humano|rec hum|rrh|'
    r'hr|chro|human\s+resources?)(?!\w)',
    re.IGNORECASE
)
_TALENTO_HUMANO_PAT = re.compile(r'talentohumano|talento.{0,5}humano|directoradetalento', re.IGNORECASE)
_CHIEF_SUPPLY_CHAIN_PAT = re.compile(r'chief\s+supply\s+chain', re.IGNORECASE)
_SUPPLY_CHAIN_MANAGER_PAT = re.compile(r'supply\s+chain\s+manager', re.IGNORECASE)
_SUPPLY_CHAIN_PAT = re.compile(r'supply\s+chain', re.IGNORECASE)
_MAINTENANCE_MANAGER_PAT = re.compile(r'maintenance\s+manager', re.IGNORECASE)
_HRBP_PAT = re.compile(r'(?<!\w)hrbp(?!\w)', re.IGNORECASE)
_HRBP_FULL_PAT = re.compile(
    r'(?<!\w)(?:(?:hr|people|human\s+resources?)\s+business\s+partner|'
    r'(?:hr|people)\s+partner|people\s+analyst)(?!\w)',
    re.IGNORECASE
)
_SIG_SIT_PAT = re.compile(r'(?<!\w)si[gt](?!\w)', re.IGNORECASE)
_SUMINISTROS_PAT = re.compile(r'(?<!\w)suministros(?!\w)', re.IGNORECASE)

_COMPOUND_FIXES = {
    'jefedesistemas':    'jefe de sistemas',
    'gerentedesistemas': 'gerente de sistemas',
    'gtetecnologia':     'gte tecnologia',
}
_FP_A_PAT = re.compile(
    r'(?<!\w)(?:fp&a|fp\s*&\s*a|fpa|fpna|financial\s+plann(?:ing|er|ig)|planeacion\s+financiera|planificacion\s+financiera)(?!\w)',
    re.IGNORECASE
)
_QUALITY_JOB_PAT = re.compile(
    r'(?:'
    r'\bde\s+(?:(?:control|aseguramiento|garantia|gestion)\s+de\s+(?:la\s+)?)?calidad\b'
    r'|\bquality\b'
    r')',
    re.IGNORECASE
)
_QUALITY_SENIOR_PAT = re.compile(
    r'(?<!\w)(?:jefe|jefa|gerente|gerenta|subgerente|subgerenta|director|directora|manager|head|lider|chief)(?!\w)',
    re.IGNORECASE
)

_PERSONA_DEFS: List[Dict] = []
_PERSONA_NAMES: set = set()

for _b in persona_bases:
    _name = str(_b['base_name'])
    _pats = _compile([_norm(k) for k in _b['keywords']])
    _PERSONA_DEFS.append({'name': _name, 'patterns': _pats, 'requires_clevel': False})
    if _b.get('has_clevel_variant'):
        _PERSONA_DEFS.append({
            'name': f'{_name} | C-Level',
            'patterns': _pats,
            'requires_clevel': True,
        })

_PERSONA_NAMES = {p['name'] for p in _PERSONA_DEFS}

_cache: Dict[str, Tuple[str, str, str]] = {}


def _get_clevel(title_norm: str) -> str:
    if _hit(title_norm, _clevel_si_pat):
        return 'Si'
    if _hit(title_norm, _clevel_no_pat):
        return 'No'
    return ''


def _get_persona(title_norm: str, clevel: str) -> str:
    if title_norm in _SPECIAL_CEO:
        return 'Chief Executive Officer'
    # Chief Supply Chain -> Operations | C-Level siempre
    if _CHIEF_SUPPLY_CHAIN_PAT.search(title_norm):
        return 'Operations | C-Level'
    # Supply Chain Manager (inglés) -> Operations | C-Level
    if _SUPPLY_CHAIN_MANAGER_PAT.search(title_norm):
        return 'Operations | C-Level'
    # Supply Chain + seniority -> Operations | C-Level
    if _SUPPLY_CHAIN_PAT.search(title_norm) and clevel == 'Si':
        return 'Operations | C-Level'
    # Maintenance Manager -> Plant Maintenance siempre
    if _MAINTENANCE_MANAGER_PAT.search(title_norm):
        return 'Plant Maintenance'
    # "HR Business Partner" y variantes escritas → siempre Generalist
    if _HRBP_FULL_PAT.search(title_norm):
        return 'Human Resources | Generalist'
    # HRBP (sigla) → C-Level si tiene indicador de jerarquía, Generalist si no
    if _HRBP_PAT.search(title_norm):
        return 'Human Resources | C-Level' if clevel == 'Si' else 'Human Resources | Generalist'
    # SIG/SIT → IT coordinator roles, nunca C-Level
    if _SIG_SIT_PAT.search(title_norm):
        return 'Inform. Technology'
    # Suministros → Procurement (evita que 'planificacion' caiga en Finance)
    if _SUMINISTROS_PAT.search(title_norm):
        return 'Procurement/Purchasing | C-Level' if clevel == 'Si' else 'Procurement/Purchasing'
    # FP&A / Financial Planning -> Financial Planning (prioridad sobre Finance/Accounting)
    if _FP_A_PAT.search(title_norm):
        return 'Financial Planning'
    # SuccessFactors / SFSF -> HR | HRIT siempre
    if _SFSF_PAT.search(title_norm):
        return 'Human Resources | HRIT'
    # Talento Humano (con o sin espacios) -> HR | C-Level
    if _TALENTO_HUMANO_PAT.search(title_norm):
        is_clevel = clevel == 'Si' or bool(re.search(r'directorade|gerentede|jefede', title_norm, re.IGNORECASE))
        return 'Human Resources | C-Level' if is_clevel else 'Human Resources | Generalist'
    # EHS -> Operations
    if _EHS_PAT.search(title_norm):
        return 'Operations | C-Level' if clevel == 'Si' else 'Operations'
    # CDO -> Analytics and Data Warehousing | C-Level siempre
    if _CDO_PAT.search(title_norm):
        return 'Analytics and Data Warehousing | C-Level'
    # Account Manager -> Sales (nunca C-Level)
    if _ACCOUNT_MANAGER_PAT.search(title_norm):
        return 'Sales'
    # Desarrollo de negocios -> Business Development (prioridad sobre Sales)
    if _DESARROLLO_NEG_PAT.search(title_norm):
        return 'Business Development'
    # Sistemas + SAP en el mismo título -> IT
    if _SISTEMAS_SAP_PAT.search(title_norm) and re.search(r'(?<!\w)sap(?!\w)', title_norm, re.IGNORECASE):
        return 'Inform. Technology | C-Level' if clevel == 'Si' else 'Inform. Technology'
    # HR genérico -> C-Level si es alto mando, Generalist si no
    if _HR_MAIN_PAT.search(title_norm):
        return 'Human Resources | C-Level' if clevel == 'Si' else 'Human Resources | Generalist'
    # Roles de calidad -> Product Engineering/Design | C-Level si es senior, Product Development si no
    if _QUALITY_JOB_PAT.search(title_norm):
        if _QUALITY_SENIOR_PAT.search(title_norm):
            return 'Product Engineering/Design | C-Level'
        else:
            return 'Product Development / R&D / Engineering'
    for persona in _PERSONA_DEFS:
        if _hit(title_norm, persona['patterns']):
            if clevel == 'Si' and persona['requires_clevel']:
                return persona['name']
            if not persona['requires_clevel']:
                if clevel == 'Si':
                    variant = f"{persona['name']} | C-Level"
                    if variant in _PERSONA_NAMES:
                        return variant
                return persona['name']
    return ''


def classify_title(title: str) -> Tuple[str, str, str]:
    """Devuelve (persona_name, lob, clevel)."""
    if not title or str(title).strip() == '':
        return '', '', ''

    title = _fix_encoding(title)

    for src, dst in reemplazos.items():
        title = title.replace(src, dst)

    title_norm = _norm(title)

    for compound, expanded in _COMPOUND_FIXES.items():
        title_norm = title_norm.replace(compound, expanded)

    if title_norm in _cache:
        return _cache[title_norm]

    clevel   = _get_clevel(title_norm)
    persona  = _get_persona(title_norm, clevel)
    lob      = ''

    if persona:
        base = persona.split(' | ')[0].strip()
        lob  = BASE_TO_LOB_OVERRIDES.get(base) or BASE_TO_LOB.get(base, '')

    if not lob:
        for pattern, fallback_lob in _fallback_pat:
            if pattern.search(title_norm):
                lob = fallback_lob
                break

    result = (persona, lob, clevel)
    _cache[title_norm] = result
    return result


# ── PROCESO PRINCIPAL ─────────────────────────────────────────────────────────

def main():
    print(f"Leyendo: {INPUT_FILE}")
    df = pd.read_excel(INPUT_FILE)

    if 'Key' not in df.columns or 'Title' not in df.columns:
        raise ValueError(f"El archivo debe tener columnas 'Key' y 'Title'. Columnas encontradas: {list(df.columns)}")

    total = len(df)
    print(f"Procesando {total} filas...")

    personas, lobs, clevels = [], [], []
    for title in df['Title']:
        p, l, c = classify_title(str(title) if pd.notna(title) else '')
        personas.append(p)
        lobs.append(l)
        clevels.append(c)

    output = pd.DataFrame({
        'Key':          df['Key'],
        'Title':        df['Title'],
        'Persona Name': personas,
        'LoB':          lobs,
        'C-Level':      clevels,
    })

    import os
    if os.path.exists(OUTPUT_FILE):
        os.remove(OUTPUT_FILE)
    output.to_excel(OUTPUT_FILE, index=False)
    print(f"Listo. {total} filas procesadas.")
    print(f"Output guardado en: {OUTPUT_FILE}")

    sin_persona = output['Persona Name'].eq('').sum()
    if sin_persona:
        print(f"  Sin persona asignada: {sin_persona} fila(s)")


if __name__ == '__main__':
    main()

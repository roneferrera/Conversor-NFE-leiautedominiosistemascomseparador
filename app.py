import streamlit as st
import xml.etree.ElementTree as ET
from datetime import datetime
import re
import zipfile
import io

try:
    import openpyxl
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    from openpyxl.utils import get_column_letter
    EXCEL_DISPONIVEL = True
except ImportError:
    EXCEL_DISPONIVEL = False

VERSAO = "V5.20-FINAL"
DATA_CADASTRO_FIXO = "01/01/2026"

# ─────────────────────────────────────────────
# TEMA ADAPTATIVO (claro/escuro)
# ─────────────────────────────────────────────
def apply_tr_theme():
    st.markdown("""
        <style>
        [data-theme="light"], :root {
            --tr-laranja:        #FF8000;
            --tr-laranja-hover:  #D64001;
            --tr-bg-sidebar:     #444444;
            --tr-bg-card:        #F5F5F5;
            --tr-bg-info:        #FFF3E0;
            --tr-bg-zip:         #E3F2FD;
            --tr-bg-zip-warn:    #FFF8E1;
            --tr-bg-cofins:      #FFF3E0;
            --tr-bg-metric:      #E9E9E9;
            --tr-texto-principal:#444444;
            --tr-texto-card:     #444444;
            --tr-texto-zip:      #1565C0;
            --tr-texto-zip-warn: #795548;
            --tr-border-zip:     #1565C0;
            --tr-border-zipw:    #F9A825;
            --tr-badge-bg:       #444444;
            --tr-badge-texto:    #FFFFFF;
        }
        [data-theme="dark"] {
            --tr-laranja:        #FF9A2E;
            --tr-laranja-hover:  #FF6600;
            --tr-bg-sidebar:     #1E1E1E;
            --tr-bg-card:        #2A2A2A;
            --tr-bg-info:        #3A2800;
            --tr-bg-zip:         #0D2137;
            --tr-bg-zip-warn:    #2D2200;
            --tr-bg-cofins:      #3A2800;
            --tr-bg-metric:      #2A2A2A;
            --tr-texto-principal:#E0E0E0;
            --tr-texto-card:     #DDDDDD;
            --tr-texto-zip:      #90CAF9;
            --tr-texto-zip-warn: #FFCC80;
            --tr-border-zip:     #1565C0;
            --tr-border-zipw:    #F9A825;
            --tr-badge-bg:       #333333;
            --tr-badge-texto:    #FF9A2E;
        }
        html, body, [class*="css"] {
            font-family: 'Segoe UI', 'Arial', sans-serif;
            color: var(--tr-texto-principal);
        }
        h1, h2, h3 { color: var(--tr-laranja); font-weight: 700; }
        section[data-testid="stSidebar"] { background-color: var(--tr-bg-sidebar) !important; }
        section[data-testid="stSidebar"] * { color: #FFFFFF !important; }
        .stButton > button { background-color: var(--tr-laranja) !important; color: #FFFFFF !important; border: none; border-radius: 4px; font-weight: bold; }
        .stButton > button:hover { background-color: var(--tr-laranja-hover) !important; }
        .stDownloadButton > button { background-color: var(--tr-laranja) !important; color: #FFFFFF !important; border: none; border-radius: 4px; font-weight: bold; }
        .stDownloadButton > button:hover { background-color: var(--tr-laranja-hover) !important; }
        hr { border-color: var(--tr-laranja); }
        [data-testid="metric-container"] { background-color: var(--tr-bg-metric); border-left: 4px solid var(--tr-laranja); border-radius: 4px; padding: 10px; }
        .instrucoes-box { background-color: var(--tr-bg-metric); border-left: 4px solid var(--tr-laranja); border-radius: 4px; padding: 16px 20px; margin: 12px 0; color: var(--tr-texto-principal); }
        .instrucoes-box h4 { color: var(--tr-laranja); margin-top: 14px; margin-bottom: 6px; }
        .instrucoes-box h4:first-child { margin-top: 0; }
        .cnpj-badge { background-color: var(--tr-badge-bg); border: 1px solid var(--tr-laranja); border-radius: 4px; padding: 6px 12px; font-family: Consolas, monospace; font-size: 13px; display: inline-block; margin: 4px 0; color: var(--tr-badge-texto); }
        .info-origem { background-color: var(--tr-bg-info); border-left: 3px solid var(--tr-laranja); border-radius: 3px; padding: 8px 12px; font-size: 12px; color: var(--tr-texto-card); margin: 6px 0; }
        .zip-info { background-color: var(--tr-bg-zip); border-left: 4px solid var(--tr-border-zip); border-radius: 4px; padding: 10px 14px; margin: 8px 0; font-size: 13px; color: var(--tr-texto-zip); }
        .zip-warn { background-color: var(--tr-bg-zip-warn); border-left: 4px solid var(--tr-border-zipw); border-radius: 4px; padding: 10px 14px; margin: 8px 0; font-size: 13px; color: var(--tr-texto-zip-warn); }
        .cofins-alert { background-color: var(--tr-bg-cofins); border: 2px solid var(--tr-laranja); border-radius: 6px; padding: 14px 18px; margin: 12px 0; color: var(--tr-texto-card); }
        [data-testid="stExpander"] summary { color: var(--tr-laranja) !important; font-weight: 600; }
        [data-testid="stDataFrame"] { border: 1px solid var(--tr-laranja); border-radius: 4px; }
        [data-testid="stProgressBar"] > div > div { background-color: var(--tr-laranja) !important; }
        </style>
    """, unsafe_allow_html=True)

st.set_page_config(
    page_title="Dominio Sistemas | Thomson Reuters",
    page_icon="🟠",
    layout="wide",
    initial_sidebar_state="expanded"
)
apply_tr_theme()

st.markdown(f"""
    <div style="background:var(--tr-bg-sidebar,#444444); padding:24px 28px 18px 28px;
                border-radius:8px; border-top:6px solid var(--tr-laranja,#FF8000); margin-bottom:28px;">
        <h2 style="color:var(--tr-laranja,#FF8000); margin:0; font-family:'Segoe UI',Arial,sans-serif;">
            🔄 Conversor XML NF-e → Dominio Sistemas &nbsp;|&nbsp; {VERSAO}
        </h2>
        <p style="color:#DDDDDD; margin:6px 0 0 0; font-family:'Segoe UI',Arial,sans-serif;">
            Converte XML de NF-e para leiaute padrao de importacao do
            <strong>Dominio Sistemas</strong>.
            Saida em <strong>ANSI (Latin-1)</strong>. Aceita <strong>XML</strong> ou <strong>ZIP</strong>.
        </p>
    </div>
""", unsafe_allow_html=True)

NS = {"nfe": "http://www.portalfiscal.inf.br/nfe"}

TABELA_GRUPOS = {
    0:  "Automatico (por CFOP/NCM)",
    1:  "GERAL",
    2:  "MERCADORIA PARA REVENDA",
    3:  "MATERIA PRIMA",
    4:  "EMBALAGENS",
    5:  "PRODUTO EM PROCESSO",
    6:  "PRODUTO ACABADO",
    7:  "SUBPRODUTO",
    8:  "PRODUTOS INTERMEDIARIOS",
    9:  "MATERIAL DE USO E CONSUMO",
    10: "ATIVO IMOBILIZADO",
    11: "SERVICOS",
    12: "OUTROS INSUMOS",
    100:"PRODUTOS NOVOS - ENTRADAS",
    500:"PRODUTOS NOVOS - SAIDAS",
}

TABELA_CST_PIS_COFINS_ENTRADA = {
    "01": "01 - Op. Tributavel - Aliq. Normal (cumulativo/nao-cumulativo)",
    "02": "02 - Op. Tributavel - Aliq. Diferenciada",
    "03": "03 - Op. Tributavel - Qtde (pauta)",
    "04": "04 - Op. Tributavel - Monofasica - Aliq. Zero",
    "05": "05 - Op. Tributavel - Substituicao Tributaria",
    "06": "06 - Op. Tributavel - Aliq. Zero",
    "07": "07 - Op. Isenta de Contribuicao",
    "08": "08 - Op. Sem Incidencia da Contribuicao",
    "09": "09 - Op. com Suspensao da Contribuicao",
    "49": "49 - Outras Operacoes de Saida",
    "50": "50 - Op. com Direito a Credito - Vinc. Excl. a Rec. Nao-Cumulativo",
    "51": "51 - Op. com Direito a Credito - Vinc. Excl. a Rec. Cumulativo",
    "52": "52 - Op. com Direito a Credito - Vinc. a Rec. Nao-Cumulativo e Cumulativo",
    "53": "53 - Op. com Direito a Credito - Vinc. a Rec. Tributadas e Nao-Tributadas",
    "54": "54 - Op. com Direito a Credito - Vinc. a Rec. Tributadas e de Exportacao",
    "55": "55 - Op. com Direito a Credito - Vinc. a Rec. Nao-Tributadas e Exportacao",
    "56": "56 - Op. com Direito a Credito - Vinc. a Rec. Tributadas, Nao-Tributadas e Exportacao",
    "60": "60 - Credito Presumido - Aquisicao Vinc. Excl. a Rec. Tributada Nao-Cumulativo",
    "61": "61 - Credito Presumido - Aquisicao Vinc. Excl. a Rec. Nao-Tributada",
    "62": "62 - Credito Presumido - Aquisicao Vinc. Excl. a Rec. de Exportacao",
    "63": "63 - Credito Presumido - Aquisicao Vinc. a Rec. Nao-Tributadas e Exportacao",
    "64": "64 - Credito Presumido - Aquisicao Vinc. a Rec. Tributadas e Nao-Tributadas",
    "65": "65 - Credito Presumido - Aquisicao Vinc. a Rec. Tributadas e de Exportacao",
    "66": "66 - Credito Presumido - Aquisicao Vinc. a Rec. Trib., Nao-Trib. e Exportacao",
    "67": "67 - Credito Presumido - Outras Operacoes",
    "70": "70 - Op. de Aquisicao sem Direito a Credito",
    "71": "71 - Op. de Aquisicao com Isencao",
    "72": "72 - Op. de Aquisicao com Suspensao",
    "73": "73 - Op. de Aquisicao a Aliq. Zero",
    "74": "74 - Op. de Aquisicao sem Incidencia da Contribuicao",
    "75": "75 - Op. de Aquisicao por Substituicao Tributaria",
    "98": "98 - Outras Operacoes de Entrada",
    "99": "99 - Outras Operacoes",
}

CST_CREDITO = {"50","51","52","53","54","55","56",
               "60","61","62","63","64","65","66","67"}

CST_SAIDA_PARA_ENTRADA_COM_CREDITO = {
    "01": "50", "02": "50", "03": "50", "04": "70", "05": "75",
    "06": "73", "07": "71", "08": "74", "09": "72", "49": "98",
}

CST_PARA_ENTRADA_SEM_CREDITO = {
    "01": "70", "02": "70", "03": "70", "04": "70", "05": "75",
    "06": "73", "07": "71", "08": "74", "09": "72", "49": "98",
    **{c: "70" for c in CST_CREDITO},
}

CST_ENTRADA_PARA_SAIDA = {
    **{c: "01" for c in CST_CREDITO},
    "70": "04", "71": "07", "72": "09", "73": "06", "74": "08",
    "75": "05", "98": "49", "99": "49",
}

def obter_cst_entrada(cst_norm: str, tem_direito_credito: bool) -> str:
    mapa = (CST_SAIDA_PARA_ENTRADA_COM_CREDITO if tem_direito_credito
            else CST_PARA_ENTRADA_SEM_CREDITO)
    return mapa.get(cst_norm, cst_norm)

MOD_FRETE_DOMINIO = {"0":"C","1":"F","2":"T","3":"R","4":"D","9":"S"}

CFOP_ACUMULADOR_PADRAO = {
    "3101": "1108", "3102": "1157", "3126": "", "3127": "",
    "3201": "", "3202": "", "3211": "", "3251": "", "3301": "",
    "3351": "", "3352": "", "3503": "", "3551": "", "3553": "",
    "3556": "", "3930": "", "3949": "",
}

CFOP_DESCRICAO = {
    "3101": "Compra p/ industrializacao - importacao direta",
    "3102": "Compra p/ comercializacao - importacao direta",
    "3126": "Compra p/ uso na prestacao de servico",
    "3127": "Compra p/ uso na prestacao de servico (via interior)",
    "3201": "Devolucao de venda p/ industrializacao",
    "3202": "Devolucao de venda p/ comercializacao",
    "3211": "Devolucao de venda de energia eletrica",
    "3251": "Compra de energia eletrica p/ distribuicao",
    "3301": "Aquisicao de servico de comunicacao",
    "3351": "Compra p/ industrializacao sob encomenda",
    "3352": "Compra p/ comercializacao sob encomenda",
    "3503": "Devolucao de venda de mercadoria exportada",
    "3551": "Compra de bem p/ ativo imobilizado",
    "3553": "Compra de material p/ uso e consumo",
    "3556": "Compra p/ industrializacao originada de encomenda",
    "3930": "Lancamento sob regime aduaneiro especial",
    "3949": "Outra entrada nao especificada",
}

MOD_PARA_ESPECIE = {
    "55": "36", "65": "41", "57": "38", "67": "45", "58": "39",
    "01": "1",  "1B": "2",  "02": "3",  "04": "6",  "06": "7",
    "07": "8",  "08": "9",  "8B": "10", "09": "11", "10": "12",
    "11": "13", "13": "18", "14": "19", "15": "20", "21": "21",
    "22": "22", "28": "27", "29": "28", "03": "31", "3A": "32", "3B": "33",
}

CFOP_TIPO_SPED = {
    "102": "0", "202": "0", "302": "0",
    "101": "1", "201": "1", "301": "1",
    "111": "1", "211": "1",
    "116": "8", "216": "8",
    "122": "8", "222": "8",
    "551": "8", "651": "8",
    "553": "7", "556": "7", "656": "7",
    "125": "5", "225": "5",
    "126": "7", "226": "7",
    "933": "9",
    "352": "6", "353": "6",
}

SPED_TIPO_PARA_GRUPO = {
    "0":  2, "1":  3, "2":  8, "3":  5, "4":  6,
    "5":  4, "6":  7, "7":  9, "8":  10,"9":  11,
    "10": 12,"99": 1,
}

PAISES_BACEN_PARA_DOMINIO = {
    "0132":1,"7560":2,"0175":3,"0230":4,"0370":5,"0400":6,"0418":7,"0434":8,"0477":9,"0531":10,
    "0590":11,"0639":12,"0647":13,"0655":14,"0698":15,"0728":16,"0736":17,"0779":18,"0809":19,"0817":20,
    "0833":21,"0850":22,"0876":23,"0884":24,"0906":25,"0930":26,"0973":27,"0981":28,"1015":29,"1058":30,
    "1082":31,"1112":32,"1155":33,"1198":34,"1279":35,"1376":36,"1414":37,"1457":38,"1490":39,"1504":40,
    "1511":41,"1546":42,"1554":43,"1589":44,"1600":45,"1635":46,"1651":47,"1694":48,"1716":49,"1750":50,
    "1767":51,"1792":52,"1830":53,"1872":54,"1880":55,"1902":56,"1937":57,"1953":58,"1961":59,"1988":60,
    "2003":61,"2070":62,"2100":63,"2127":64,"2151":65,"2186":66,"2291":67,"2321":68,"2356":69,"2399":70,
    "2402":71,"2445":72,"2453":73,"2461":74,"2484":75,"2496":76,"2518":77,"2534":78,"2550":79,"2593":80,
    "2674":81,"2712":82,"2755":83,"2810":84,"2836":85,"2895":86,"2917":87,"2933":88,"2976":89,"3018":90,
    "3050":91,"3093":92,"3107":93,"3131":94,"3174":95,"3204":96,"3212":97,"3255":98,"3298":99,"3310":100,
    "3344":101,"3352":102,"3360":103,"3417":104,"3450":105,"3484":106,"3492":107,"3557":108,"3573":109,"3611":110,
    "3654":111,"3697":112,"3727":113,"3751":114,"3794":115,"3808":116,"3832":117,"3867":118,"3883":119,"3913":120,
    "3964":121,"3999":122,"4030":123,"4111":124,"4200":125,"4235":126,"4260":127,"4278":128,"4316":129,"4340":130,
    "4383":131,"4405":132,"4421":133,"4456":134,"4472":135,"4499":136,"4502":137,"4553":138,"4588":139,"4618":140,
    "4642":141,"4677":142,"4723":143,"4740":144,"4766":145,"4774":146,"4855":147,"4880":148,"4936":149,"4944":150,
    "4952":151,"5010":152,"5053":153,"5070":154,"5088":155,"5096":156,"5177":157,"5215":158,"5258":159,"5282":160,
    "5380":161,"5428":162,"5487":163,"5568":164,"5665":165,"5738":166,"5754":167,"5762":168,"5800":169,"5835":170,
    "5851":171,"5894":172,"5932":173,"5991":174,"6033":175,"6076":176,"6114":177,"6238":178,"6254":179,"6289":180,
    "6300":181,"6327":182,"6408":183,"6432":184,"6459":185,"6505":186,"6513":187,"6548":188,"6580":189,"6599":190,
    "6645":191,"6700":192,"6750":193,"6769":194,"6777":195,"6781":196,"6793":197,"6807":198,"6815":199,"6858":200,
    "6866":201,"6904":202,"6912":203,"7005":204,"7030":205,"7056":206,"7102":207,"7153":208,"7200":209,"7285":210,
    "7315":211,"7358":212,"7370":213,"7412":214,"7447":215,"7455":216,"7501":217,"7544":218,"7552":219,"7590":220,
    "7595":221,"7641":222,"7676":223,"7706":224,"7722":225,"7757":226,"7765":227,"7773":228,"7781":229,"7820":230,
    "7838":231,"7889":232,"7919":233,"7951":234,"7994":235,"8001":236,"8052":237,"8079":238,"8087":239,"8109":240,
    "8150":241,"8168":242,"8176":243,"8230":244,"8273":245,"8281":248,"8311":249,"8338":250,"8346":251,"8451":252,
    "8478":253,"8486":254,"8494":255,"8508":256,"8516":257,"8524":258,"8532":259,"8540":260,"8559":261,"8567":262,
    "8575":263,"8583":264,"8591":265,"8605":266,"8613":267,"8630":268,
}

PAISES_NOME_PARA_DOMINIO = {
    "AFEGANISTAO":1,"AFRICA DO SUL":2,"ALBANIA":3,"ALEMANHA":4,"ANDORRA":5,"ANGOLA":6,
    "ANGUILLA":7,"ANTIGUA E BARBUDA":8,"ANTILHAS HOLANDESAS":9,"ARABIA SAUDITA":10,
    "ARGELIA":11,"ARGENTINA":12,"ARMENIA":13,"ARUBA":14,"AUSTRALIA":15,"AUSTRIA":16,
    "AZERBAIJAO":17,"BAHAMAS":18,"BAHREIN":19,"BANGLADESH":20,"BARBADOS":21,"BELARUS":22,
    "BELGICA":23,"BELIZE":24,"BENIN":25,"BERMUDAS":26,"BOLIVIA":27,"BOSNIA":28,
    "BOTSUANA":29,"BRASIL":30,"BRUNEI":31,"BULGARIA":32,"BURKINA FASO":33,"BURUNDI":34,
    "BUTAO":35,"CABO VERDE":36,"CAMAROES":37,"CAMBOJA":38,"CANADA":39,"CANARIAS":41,
    "CATAR":42,"CAYMAN":43,"CAZAQUISTAO":44,"CHADE":45,"CHILE":46,"CHINA":47,"CHIPRE":48,
    "CHRISTMAS":49,"CINGAPURA":50,"SINGAPURA":50,"COCOS":51,"COLOMBIA":52,"COMORES":53,
    "CONGO":54,"COOK":56,"COREIA DO NORTE":57,"COREIA DO SUL":58,"COSTA DO MARFIM":59,
    "COSTA RICA":60,"KUWAIT":61,"CROACIA":62,"CUBA":63,"DINAMARCA":64,"DJIBUTI":65,
    "DOMINICA":66,"EGITO":67,"EL SALVADOR":68,"EMIRADOS ARABES UNIDOS":69,"EQUADOR":70,
    "ERITREIA":71,"ESCOCIA":72,"ESLOVACA":73,"ESLOVENIE":74,"ESPANHA":75,
    "ESTADOS UNIDOS":76,"ESTONIA":77,"ETIOPIA":78,"FALKLAND":79,"FEROE":80,"FIJI":81,
    "FILIPINAS":82,"FINLANDIA":83,"FORMOSA":84,"TAIWAN":84,"FRANCA":85,"GABAO":86,
    "GALES":87,"GAMBIA":88,"GANA":89,"GEORGIA":90,"GIBRALTAR":91,"GRA-BRETANHA":92,
    "GRANADA":93,"GRECIA":94,"GROENLANDIA":95,"GUADALUPE":96,"GUAM":97,"GUATEMALA":98,
    "GUIANA":99,"GUIANA FRANCESA":100,"GUINE":101,"GUINE-BISSAU":102,"GUINE-EQUATORIAL":103,
    "HAITI":104,"HOLANDA":105,"PAISES BAIXOS":105,"HONDURAS":106,"HONG KONG":107,
    "HUNGRIA":108,"IEMEN":109,"INDIA":110,"INDONESIA":111,"INGLATERRA":112,"IRA":113,
    "IRAQUE":114,"IRLANDA":115,"IRLANDA DO NORTE":116,"ISLANDIA":117,"ISRAEL":118,
    "ITALIA":119,"SERVIA":120,"JAMAICA":121,"JAPAO":122,"JOHNSTON":123,"JORDANIA":124,
    "KIRIBATI":125,"LAOS":126,"LEBUAN":127,"LESOTO":128,"LETONIA":129,"LIBANO":130,
    "LIBERIA":131,"LIBIA":132,"LIECHTENSTEIN":133,"LITUANIA":134,"LUXEMBURGO":135,
    "MACAU":136,"MACEDONIA DO NORTE":137,"MADAGASCAR":138,"MADEIRA":139,"MALASIA":140,
    "MALAVI":141,"MALDIVAS":142,"MALI":143,"MALTA":144,"MAN":145,"MARIANAS DO NORTE":146,
    "MARROCOS":147,"MARSHALL":148,"MARTINICA":149,"MAURICIO":150,"MAURITANIA":151,
    "MEXICO":152,"MIANMAR":153,"BIRMANIA":153,"MICRONESIA":154,"MIDWAY":155,
    "MOCAMBIQUE":156,"MOLDAVIA":157,"MONACO":158,"MONGOLIA":159,"MONTSERRAT":160,
    "NAMIBIA":161,"NAURU":162,"NEPAL":163,"NICARAGUA":164,"NIGER":165,"NIGERIA":166,
    "NIUE":167,"NORFOLK":168,"NORUEGA":169,"NOVA CALEDONIA":170,"NOVA ZELANDIA":171,
    "OMA":172,"PALAU":173,"PANAMA":174,"PAPUA NOVA GUINE":175,"PAQUISTAO":176,
    "PARAGUAI":177,"PERU":178,"PITCAIRN":179,"POLINESIA FRANCESA":180,"POLONIA":181,
    "PORTO RICO":182,"PORTUGAL":183,"QUENIA":184,"QUIRGUIZ":185,"REINO UNIDO":186,
    "REPUBLICA CENTRO-AFRICANA":187,"REPUBLICA DOMINICANA":188,"REUNIAO":189,
    "ROMENIA":190,"RUANDA":191,"RUSSIA":192,"SAARA OCIDENTAL":193,"SALOMAO":194,
    "SAMOA":195,"SAMOA AMERICANA":196,"SAN MARINO":197,"SANTA HELENA":198,
    "SANTA LUCIA":199,"SAO CRISTOVAO E NEVES":200,"SAO PEDRO E MIQUELON":201,
    "SAO TOME E PRINCIPE":202,"SAO VICENTE E GRANADINA":203,"SENEGAL":204,
    "SERRA LEOA":205,"SEYCHELLE":206,"SIRIA":207,"SOMALIA":208,"SRI LANKA":209,
    "ESWATINI":210,"SUAZILANDIA":210,"SUDAO":211,"SUECIA":212,"SUICA":213,
    "SURINAME":214,"TADJIQUISTAO":215,"TAILANDIA":216,"TANZANIA":217,"TCHECA":218,
    "TERRITORIO BRITANICO":219,"TIMOR LESTE":220,"TOGO":221,"TONGA":222,"TOQUELAU":223,
    "TRINIDAD E TOBAGO":224,"TUNISIA":225,"TURCAS E CAICOS":226,"TURCOMENISTAO":227,
    "TURQUIA":228,"TUVALU":229,"UCRANIA":230,"UGANDA":231,"URUGUAI":232,
    "UZBEQUISTAO":233,"VANUATU":234,"VATICANO":235,"VENEZUELA":236,"VIETNA":237,
    "VIRGENS BRITANICAS":238,"VIRGENS EUA":239,"WAKE":240,"WALLIS E FUTUNA":241,
    "ZAMBIA":242,"ZIMBABUE":243,"ZONA DO CANAL DO PANAMA":244,"MONTENEGRO":245,
    "QATAR":249,"SAINT KITTS E NEVIS":250,"CURACAO":256,"MAYOTTE":261,
    "PALESTINA":266,"SUDAO DO SUL":267,
}

# ─────────────────────────────────────────────
# HELPERS
# ─────────────────────────────────────────────
def sanitizar_xml_bytes(raw: bytes) -> bytes:
    if not raw:
        return raw
    if raw.startswith(b'\xef\xbb\xbf'):
        raw = raw[3:]
    elif raw.startswith(b'\xff\xfe') or raw.startswith(b'\xfe\xff'):
        raw = raw[2:]
    return raw

def sanitizar_texto_livre(texto: str) -> str:
    """Remove caracteres que quebram o leiaute pipe do Dominio."""
    if not texto:
        return texto
    return (texto
        .replace("|", "/")
        .replace("\n", " ")
        .replace("\r", " ")
        .replace("\t", " "))

def resolver_codigo_pais_dominio(c_pais_xml: str, x_pais_xml: str) -> str:
    c_norm = (c_pais_xml or "").strip().zfill(4)
    if c_norm in PAISES_BACEN_PARA_DOMINIO:
        return str(PAISES_BACEN_PARA_DOMINIO[c_norm])
    if x_pais_xml:
        nome = x_pais_xml.upper().strip()
        if nome in PAISES_NOME_PARA_DOMINIO:
            return str(PAISES_NOME_PARA_DOMINIO[nome])
        for chave, cod in PAISES_NOME_PARA_DOMINIO.items():
            if chave in nome or nome in chave:
                return str(cod)
    return c_pais_xml or ""

def get_text(element, path: str, default: str = "") -> str:
    if element is None:
        return default
    found = element.find(path, NS)
    if found is not None and found.text:
        return found.text.strip()
    return default

def fmt_decimal(value: str, decimals: int = 2) -> str:
    if not value:
        return ""
    try:
        v = float(str(value).replace(",", "."))
        return f"{v:.{decimals}f}".replace(".", ",")
    except (ValueError, TypeError):
        return str(value)

def fmt_valor(value: str, decimals: int = 2) -> str:
    if value is None or str(value).strip() == "":
        return f"{0:.{decimals}f}".replace(".", ",")
    try:
        v = float(str(value).replace(",", "."))
        return f"{v:.{decimals}f}".replace(".", ",")
    except (ValueError, TypeError):
        return f"{0:.{decimals}f}".replace(".", ",")

def fmt_date(iso_date: str) -> str:
    if not iso_date:
        return ""
    try:
        return datetime.strptime(iso_date[:10], "%Y-%m-%d").strftime("%d/%m/%Y")
    except ValueError:
        return iso_date

def pipe_join(fields: list) -> str:
    return "|" + "|".join(str(f) for f in fields) + "|"

def encode_ansi(conteudo: str) -> bytes:
    resultado = []
    for char in conteudo:
        try:
            resultado.append(char.encode("latin-1"))
        except UnicodeEncodeError:
            resultado.append(b"?")
    return b"".join(resultado)

def somente_numeros(valor: str) -> str:
    return re.sub(r"[^0-9]", "", valor or "")

def extrair_chave_nfe(nfe_root) -> str:
    for path in ["nfe:infNFe", "nfe:NFe/nfe:infNFe", ".//nfe:infNFe"]:
        inf_nfe = nfe_root.find(path, NS)
        if inf_nfe is not None:
            id_attr = inf_nfe.get("Id", "")
            if id_attr:
                chave_n = re.sub(r"[^0-9]", "", re.sub(r"^NFe", "", id_attr))
                if len(chave_n) == 44:
                    return chave_n
    for path in ["nfe:Id", "nfe:NFe/nfe:Id", ".//nfe:Id"]:
        id_node = nfe_root.find(path, NS)
        if id_node is not None and id_node.text:
            chave_n = re.sub(r"[^0-9]", "", re.sub(r"^NFe", "", id_node.text.strip()))
            if len(chave_n) == 44:
                return chave_n
    for path in ["nfe:protNFe/nfe:infProt/nfe:chNFe", ".//nfe:chNFe"]:
        ch_node = nfe_root.find(path, NS)
        if ch_node is not None and ch_node.text:
            chave_n = re.sub(r"[^0-9]", "", ch_node.text.strip())
            if len(chave_n) == 44:
                return chave_n
    return ""

def normalizar_nfe_root(root) -> object:
    nfe = root.find("nfe:NFe", NS)
    if nfe is not None:
        return nfe
    if root.find("nfe:infNFe", NS) is not None:
        return root
    nfe_any = root.find(".//nfe:NFe", NS)
    if nfe_any is not None:
        return nfe_any
    return root

def safe_float(v: str) -> float:
    try:
        return float(str(v).replace(",", ".") or "0")
    except (ValueError, TypeError):
        return 0.0

def localizar_grupo_cofins(det):
    imp = det.find("nfe:imposto", NS)
    if imp is None:
        return None
    cof_node = imp.find("nfe:COFINS", NS)
    if cof_node is None:
        return None
    for ct in ["COFINSAliq","COFINSQtde","COFINSNT","COFINSOutr"]:
        cn = cof_node.find(f"nfe:{ct}", NS)
        if cn is not None:
            return cn
    return None

def aplicar_override_cofins(aliq_raw: str, bc_raw: str, v_cof_raw: str,
                            aliq_cof_override: float = None) -> tuple:
    """Retorna (aliquota, valor, aplicado). Substitui 10,25% pela aliquota de override."""
    aliq = safe_float(aliq_raw)
    if aliq_cof_override is not None and abs(aliq - 10.25) < 0.001:
        valor = round(safe_float(bc_raw) * aliq_cof_override / 100.0, 2)
        return aliq_cof_override, valor, True
    return aliq, safe_float(v_cof_raw), False

def parse_xml_seguro(raw_bytes: bytes):
    if not raw_bytes:
        return None, "Arquivo vazio (0 bytes)"
    limpo = sanitizar_xml_bytes(raw_bytes)
    try:
        return ET.fromstring(limpo), None
    except ET.ParseError:
        pass
    try:
        texto = limpo.decode("utf-8", errors="replace")
        return ET.fromstring(texto.encode("utf-8")), None
    except ET.ParseError:
        pass
    try:
        texto = limpo.decode("latin-1", errors="replace")
        return ET.fromstring(texto.encode("utf-8")), None
    except ET.ParseError as e:
        return None, f"XML invalido: {e}"

def detectar_especie_por_mod(nfe_root) -> str:
    ide = nfe_root.find("nfe:infNFe/nfe:ide", NS)
    mod = get_text(ide, "nfe:mod") if ide is not None else ""
    return MOD_PARA_ESPECIE.get(mod, "36")

def extrair_cfops_importacao_dos_arquivos(arquivos: list) -> list:
    cfops = set()
    for arq in arquivos:
        root, erro = parse_xml_seguro(arq["bytes"])
        if root is None:
            continue
        nfe = normalizar_nfe_root(root)
        for det in nfe.findall("nfe:infNFe/nfe:det", NS):
            cfop = get_text(det.find("nfe:prod", NS), "nfe:CFOP").strip()
            if cfop.startswith("3"):
                cfops.add(cfop)
    return sorted(cfops)

def resolver_acumulador_por_cfop(cfop: str, mapa_customizado: dict,
                                  acumulador_fallback: str = "1157") -> str:
    if cfop in mapa_customizado:
        return mapa_customizado[cfop]
    if cfop in CFOP_ACUMULADOR_PADRAO:
        return CFOP_ACUMULADOR_PADRAO[cfop]
    return acumulador_fallback

def calcular_aliquotas_padrao_nota(nfe_root, aliq_cof_override: float = None) -> tuple:
    det_list = nfe_root.findall("nfe:infNFe/nfe:det", NS)
    pis_vals, cof_vals = [], []
    for det in det_list:
        imp = det.find("nfe:imposto", NS)
        if imp is None:
            continue
        pis_node = imp.find("nfe:PIS", NS)
        if pis_node is not None:
            for pt in ["PISAliq","PISQtde","PISNT","PISOutr"]:
                pn = pis_node.find(f"nfe:{pt}", NS)
                if pn is not None:
                    v = safe_float(get_text(pn,"nfe:pPIS") or get_text(pn,"nfe:vAliqProd"))
                    if v > 0:
                        pis_vals.append(v)
                    break
        cof_node = imp.find("nfe:COFINS", NS)
        if cof_node is not None:
            for ct in ["COFINSAliq","COFINSQtde","COFINSNT","COFINSOutr"]:
                cn = cof_node.find(f"nfe:{ct}", NS)
                if cn is not None:
                    v = safe_float(get_text(cn,"nfe:pCOFINS") or get_text(cn,"nfe:vAliqProd"))
                    if aliq_cof_override is not None and abs(v - 10.25) < 0.001:
                        v = aliq_cof_override
                    if v > 0:
                        cof_vals.append(v)
                    break
    def majoritaria(vals):
        if not vals:
            return 0.0
        return max(set(vals), key=vals.count)
    return majoritaria(pis_vals), majoritaria(cof_vals)

def is_nota_importacao(nfe_root) -> bool:
    """Importacao = NF-e de entrada (tpNF 0) com CFOP 3xxx."""
    ide = nfe_root.find("nfe:infNFe/nfe:ide", NS)
    if get_text(ide, "nfe:tpNF") != "0":
        return False
    det_list = nfe_root.findall("nfe:infNFe/nfe:det", NS)
    if not det_list:
        return False
    cfop = get_text(det_list[0].find("nfe:prod", NS), "nfe:CFOP")
    return cfop.startswith("3")

def classificar_xml(nome: str, raw: bytes) -> tuple:
    """Retorna ('importacao' | 'ignorado' | 'erro', descricao)."""
    if not raw:
        return "erro", f"{nome} (arquivo vazio)"
    root, erro = parse_xml_seguro(raw)
    if root is None:
        return "erro", f"{nome} ({erro})"
    nfe = normalizar_nfe_root(root)
    if is_nota_importacao(nfe):
        return "importacao", ""
    ide      = nfe.find("nfe:infNFe/nfe:ide", NS)
    tp_nf    = get_text(ide, "nfe:tpNF") or "N/A"
    det_list = nfe.findall("nfe:infNFe/nfe:det", NS)
    cfop     = get_text(det_list[0].find("nfe:prod", NS), "nfe:CFOP") if det_list else ""
    return "ignorado", f"{nome} (tpNF {tp_nf}, CFOP {cfop or 'N/A'})"

def extrair_xmls_importacao_do_zip(zip_bytes: bytes) -> tuple:
    xmls_importacao, ignorados, erros_parse = [], [], []
    total_xml = 0
    try:
        with zipfile.ZipFile(io.BytesIO(zip_bytes)) as zf:
            for entry in zf.infolist():
                nome = entry.filename
                if entry.is_dir() or not nome.lower().endswith(".xml"):
                    continue
                total_xml += 1
                nome_curto = nome.split("/")[-1]
                xml_bytes_item = zf.read(nome)
                status, info = classificar_xml(nome_curto, xml_bytes_item)
                if status == "importacao":
                    xmls_importacao.append({
                        "nome": nome_curto,
                        "bytes": sanitizar_xml_bytes(xml_bytes_item)
                    })
                elif status == "ignorado":
                    ignorados.append(info)
                else:
                    erros_parse.append(info)
    except zipfile.BadZipFile:
        return [], 0, [], ["Arquivo ZIP invalido ou corrompido."]
    return xmls_importacao, total_xml, ignorados, erros_parse

def extrair_cnpj_empresa(nfe_root, cnpj_fallback: str = "") -> tuple:
    importacao = is_nota_importacao(nfe_root)
    if not importacao:
        dest = nfe_root.find("nfe:infNFe/nfe:dest", NS)
        if dest is not None:
            cnpj = get_text(dest, "nfe:CNPJ")
            if cnpj:
                return cnpj, "XML — <dest><CNPJ>"
            cpf = get_text(dest, "nfe:CPF")
            if cpf:
                return cpf, "XML — <dest><CPF>"
    if cnpj_fallback:
        return somente_numeros(cnpj_fallback), "Manual (fallback)"
    emit = nfe_root.find("nfe:infNFe/nfe:emit", NS)
    cnpj_emit = get_text(emit, "nfe:CNPJ") if emit is not None else ""
    if cnpj_emit:
        return cnpj_emit, "XML — <emit><CNPJ>"
    return "", "Nao encontrado"

def detectar_ipi_zero_nao_isento(nfe_root) -> bool:
    CST_IPI_ISENTAS = {"02","03","04","05"}
    for det in nfe_root.findall("nfe:infNFe/nfe:det", NS):
        imp = det.find("nfe:imposto", NS)
        if imp is None:
            continue
        ipi_trib = imp.find("nfe:IPI/nfe:IPITrib", NS)
        if ipi_trib is not None:
            cst   = get_text(ipi_trib, "nfe:CST").strip().zfill(2)
            v_ipi = safe_float(get_text(ipi_trib, "nfe:vIPI"))
            if v_ipi == 0 and cst not in CST_IPI_ISENTAS:
                return True
    return False

def tratar_numero_di(n_di_raw: str) -> str:
    if not n_di_raw:
        return ""
    apenas_numeros = somente_numeros(n_di_raw)
    if len(apenas_numeros) < 4:
        return apenas_numeros
    sem_ano = apenas_numeros[2:]
    sem_dv  = sem_ano[:-1]
    return str(int(sem_dv))

def detectar_cofins_1025_nos_arquivos(arquivos: list) -> bool:
    for arq in arquivos:
        root_s, _ = parse_xml_seguro(arq["bytes"])
        if root_s is None:
            continue
        nfe_s = normalizar_nfe_root(root_s)
        for det in nfe_s.findall("nfe:infNFe/nfe:det", NS):
            imp = det.find("nfe:imposto", NS)
            if imp is None:
                continue
            cof_node = imp.find("nfe:COFINS", NS)
            if cof_node is not None:
                for ct in ["COFINSAliq","COFINSQtde","COFINSNT","COFINSOutr"]:
                    cn = cof_node.find(f"nfe:{ct}", NS)
                    if cn is not None:
                        v = safe_float(
                            get_text(cn, "nfe:pCOFINS") or
                            get_text(cn, "nfe:vAliqProd")
                        )
                        if abs(v - 10.25) < 0.001:
                            return True
                        break
    return False

# ─────────────────────────────────────────────
# EXTRAÇÃO EXCEL
# ─────────────────────────────────────────────
def extrair_dados_impostos_itens(nfe_root, nome_arquivo: str,
                                  aliq_pis_pad: float = 0.0,
                                  aliq_cof_pad: float = 0.0,
                                  tem_direito_credito: bool = True,
                                  aliq_cof_override: float = None) -> list:
    ide   = nfe_root.find("nfe:infNFe/nfe:ide", NS)
    emit  = nfe_root.find("nfe:infNFe/nfe:emit", NS)
    dest  = nfe_root.find("nfe:infNFe/nfe:dest", NS)
    importacao = is_nota_importacao(nfe_root)
    nNF   = get_text(ide, "nfe:nNF")
    dhEmi = fmt_date(get_text(ide, "nfe:dhEmi"))
    chave = extrair_chave_nfe(nfe_root)
    emit_nome = get_text(emit, "nfe:xNome") if emit is not None else ""
    forn_nome = get_text(dest, "nfe:xNome") if (importacao and dest is not None) else emit_nome
    linhas = []
    for det in nfe_root.findall("nfe:infNFe/nfe:det", NS):
        seq  = det.get("nItem", "")
        prod = det.find("nfe:prod", NS)
        imp  = det.find("nfe:imposto", NS)
        cod_prod  = get_text(prod, "nfe:cProd")
        desc_prod = sanitizar_texto_livre(get_text(prod, "nfe:xProd"))
        ncm       = get_text(prod, "nfe:NCM")
        cfop      = get_text(prod, "nfe:CFOP")
        qtd       = get_text(prod, "nfe:qCom")
        v_unit    = get_text(prod, "nfe:vUnCom")
        v_prod    = get_text(prod, "nfe:vProd")
        v_outro   = get_text(prod, "nfe:vOutro")
        v_desc    = get_text(prod, "nfe:vDesc")
        cst_icms = aliq_icms = bc_icms = v_icms = v_icms_des = ""
        if imp is not None:
            for tp in ["ICMS00","ICMS10","ICMS20","ICMS30","ICMS40","ICMS51","ICMS60",
                       "ICMS70","ICMS90","ICMSSN101","ICMSSN102","ICMSSN201",
                       "ICMSSN202","ICMSSN500","ICMSSN900"]:
                node = imp.find(f"nfe:ICMS/nfe:{tp}", NS)
                if node is not None:
                    cst_icms  = get_text(node,"nfe:CST") or get_text(node,"nfe:CSOSN")
                    aliq_icms = get_text(node,"nfe:pICMS")
                    bc_icms   = get_text(node,"nfe:vBC")
                    v_icms    = get_text(node,"nfe:vICMS")
                    v_icms_des= get_text(node,"nfe:vICMSDeson")
                    break
        cst_ipi = aliq_ipi = bc_ipi = v_ipi = ""
        if imp is not None:
            ipi_trib = imp.find("nfe:IPI/nfe:IPITrib", NS)
            ipi_nt   = imp.find("nfe:IPI/nfe:IPINT", NS)
            if ipi_trib is not None:
                cst_ipi  = get_text(ipi_trib,"nfe:CST")
                aliq_ipi = get_text(ipi_trib,"nfe:pIPI")
                bc_ipi   = get_text(ipi_trib,"nfe:vBC")
                v_ipi    = get_text(ipi_trib,"nfe:vIPI")
            elif ipi_nt is not None:
                cst_ipi = get_text(ipi_nt,"nfe:CST")
                v_ipi   = "0.00"
        cst_pis_xml = aliq_pis = bc_pis = v_pis = ""
        if imp is not None:
            pis_node = imp.find("nfe:PIS", NS)
            if pis_node is not None:
                for pt in ["PISAliq","PISQtde","PISNT","PISOutr"]:
                    pn = pis_node.find(f"nfe:{pt}", NS)
                    if pn is not None:
                        cst_pis_xml = str(get_text(pn,"nfe:CST")).strip().zfill(2)
                        aliq_pis    = get_text(pn,"nfe:pPIS") or get_text(pn,"nfe:vAliqProd")
                        bc_pis      = get_text(pn,"nfe:vBC")
                        v_pis       = get_text(pn,"nfe:vPIS")
                        break
        cst_cof_xml = aliq_cof = bc_cof = v_cof = ""
        if imp is not None:
            cof_node = imp.find("nfe:COFINS", NS)
            if cof_node is not None:
                for ct in ["COFINSAliq","COFINSQtde","COFINSNT","COFINSOutr"]:
                    cn = cof_node.find(f"nfe:{ct}", NS)
                    if cn is not None:
                        cst_cof_xml = str(get_text(cn,"nfe:CST")).strip().zfill(2)
                        aliq_cof    = get_text(cn,"nfe:pCOFINS") or get_text(cn,"nfe:vAliqProd")
                        bc_cof      = get_text(cn,"nfe:vBC")
                        v_cof       = get_text(cn,"nfe:vCOFINS")
                        break
        bc_ii = v_ii = ""
        if imp is not None:
            ii_node = imp.find("nfe:II", NS)
            if ii_node is not None:
                bc_ii = get_text(ii_node,"nfe:vBC")
                v_ii  = get_text(ii_node,"nfe:vII")
        aliq_pis_f = safe_float(aliq_pis)
        aliq_cof_f, v_cof_f, _ = aplicar_override_cofins(aliq_cof, bc_cof, v_cof, aliq_cof_override)
        cst_pis_ef = obter_cst_entrada(cst_pis_xml, tem_direito_credito)
        cst_cof_ef = obter_cst_entrada(cst_cof_xml, tem_direito_credito)
        pis_convertido_credito = cst_pis_ef != cst_pis_xml and cst_pis_ef in CST_CREDITO
        cof_convertido_credito = cst_cof_ef != cst_cof_xml and cst_cof_ef in CST_CREDITO
        def _f(v): return safe_float(v)
        linhas.append({
            "Arquivo":nome_arquivo,"NF":nNF,"Emissao":dhEmi,"Fornecedor":forn_nome,
            "Chave NF-e":chave,"Item":seq,"Cod. Produto":cod_prod,"Descricao":desc_prod,
            "NCM":ncm,"CFOP":cfop,"Qtd":_f(qtd),"V. Unit.":_f(v_unit),"V. Prod.":_f(v_prod),
            "V. Outro":_f(v_outro),"V. Desc.":_f(v_desc),"CST ICMS":cst_icms,
            "BC ICMS":_f(bc_icms),"Aliq. ICMS %":_f(aliq_icms),"V. ICMS":_f(v_icms),
            "V. ICMS Deson":_f(v_icms_des),"CST IPI":cst_ipi,"BC IPI":_f(bc_ipi),
            "Aliq. IPI %":_f(aliq_ipi),"V. IPI":_f(v_ipi),"BC II":_f(bc_ii),"V. II":_f(v_ii),
            "CST PIS (XML)":cst_pis_xml,"CST PIS (Efet)":cst_pis_ef,"BC PIS":_f(bc_pis),
            "Aliq. PIS %":aliq_pis_f,"V. PIS":_f(v_pis),"CST COF (XML)":cst_cof_xml,
            "CST COF (Efet)":cst_cof_ef,"BC COFINS":_f(bc_cof),"Aliq. COFINS %":aliq_cof_f,
            "V. COFINS":v_cof_f,"Aliq. PIS Padrao":aliq_pis_pad,"Aliq. COF Padrao":aliq_cof_pad,
            "PIS c/ Credito":"SIM" if pis_convertido_credito else "NAO",
            "COF c/ Credito":"SIM" if cof_convertido_credito else "NAO",
        })
    return linhas

# ─────────────────────────────────────────────
# EXCEL
# ─────────────────────────────────────────────
def gerar_excel_relatorio(dados_itens: list) -> bytes:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Impostos por Item"
    cinza_esc = "444444"; laranja = "FF8000"
    subhdr_icms  = PatternFill("solid", fgColor="1565C0")
    subhdr_ipi   = PatternFill("solid", fgColor="6A1B9A")
    subhdr_ii    = PatternFill("solid", fgColor="BF360C")
    subhdr_pis   = PatternFill("solid", fgColor="1B5E20")
    subhdr_cof   = PatternFill("solid", fgColor="E65100")
    subhdr_prod  = PatternFill("solid", fgColor=laranja)
    subhdr_ident = PatternFill("solid", fgColor=cinza_esc)
    subhdr_red   = PatternFill("solid", fgColor="880000")
    white_font   = Font(bold=True, color="FFFFFF", size=9)
    alt_fill     = PatternFill("solid", fgColor="E9E9E9")
    alt_fill2    = PatternFill("solid", fgColor="FFFFFF")
    center       = Alignment(horizontal="center", vertical="center")
    left         = Alignment(horizontal="left",   vertical="center")
    thin         = Side(style="thin", color="CCCCCC")
    border       = Border(left=thin, right=thin, top=thin, bottom=thin)
    green_fill   = PatternFill("solid", fgColor="E8F5E9")
    yellow_fill  = PatternFill("solid", fgColor="FFF9C4")
    orange_fill  = PatternFill("solid", fgColor="FFF3E0")
    if not dados_itens:
        ws["A1"] = "Nenhum dado disponivel."
        buf = io.BytesIO(); wb.save(buf); return buf.getvalue()
    colunas = list(dados_itens[0].keys())
    grupos = {
        "Identificacao": ["Arquivo","NF","Emissao","Fornecedor","Chave NF-e","Item"],
        "Produto":       ["Cod. Produto","Descricao","NCM","CFOP","Qtd","V. Unit.","V. Prod.","V. Outro","V. Desc."],
        "ICMS":          ["CST ICMS","BC ICMS","Aliq. ICMS %","V. ICMS","V. ICMS Deson"],
        "IPI":           ["CST IPI","BC IPI","Aliq. IPI %","V. IPI"],
        "II":            ["BC II","V. II"],
        "PIS":           ["CST PIS (XML)","CST PIS (Efet)","BC PIS","Aliq. PIS %","V. PIS"],
        "COFINS":        ["CST COF (XML)","CST COF (Efet)","BC COFINS","Aliq. COFINS %","V. COFINS"],
        "Credito":       ["Aliq. PIS Padrao","Aliq. COF Padrao","PIS c/ Credito","COF c/ Credito"],
    }
    cor_grupo = {
        "Identificacao": subhdr_ident, "Produto": subhdr_prod,
        "ICMS": subhdr_icms, "IPI": subhdr_ipi, "II": subhdr_ii,
        "PIS": subhdr_pis, "COFINS": subhdr_cof, "Credito": subhdr_red,
    }
    col_grupo = {}
    for grp, cols in grupos.items():
        for c in cols:
            col_grupo[c] = grp
    col_idx = 1
    for grp, cols in grupos.items():
        start = col_idx; end = col_idx + len(cols) - 1
        ws.merge_cells(start_row=1, start_column=start, end_row=1, end_column=end)
        cell = ws.cell(row=1, column=start, value=grp)
        cell.fill = cor_grupo[grp]; cell.font = white_font
        cell.alignment = center; cell.border = border
        col_idx = end + 1
    for ci, col in enumerate(colunas, start=1):
        cell = ws.cell(row=2, column=ci, value=col)
        grp  = col_grupo.get(col, "Identificacao")
        cell.fill = cor_grupo[grp]; cell.font = white_font
        cell.alignment = center; cell.border = border
    cols_num = {
        "Qtd","V. Unit.","V. Prod.","V. Outro","V. Desc.","BC ICMS","Aliq. ICMS %","V. ICMS",
        "V. ICMS Deson","BC IPI","Aliq. IPI %","V. IPI","BC II","V. II","BC PIS","Aliq. PIS %",
        "V. PIS","BC COFINS","Aliq. COFINS %","V. COFINS","Aliq. PIS Padrao","Aliq. COF Padrao"
    }
    for ri, row in enumerate(dados_itens, start=3):
        fill_base = alt_fill if ri % 2 == 1 else alt_fill2
        pis_cred  = row.get("PIS c/ Credito") == "SIM"
        cof_cred  = row.get("COF c/ Credito") == "SIM"
        aliq_pis_row = row.get("Aliq. PIS %", 0.0)
        aliq_cof_row = row.get("Aliq. COFINS %", 0.0)
        aliq_pis_pad = row.get("Aliq. PIS Padrao", 0.0)
        aliq_cof_pad = row.get("Aliq. COF Padrao", 0.0)
        pis_reduzida  = (aliq_pis_pad > 0 and aliq_pis_row < aliq_pis_pad)
        cof_reduzida  = (aliq_cof_pad > 0 and aliq_cof_row < aliq_cof_pad)
        pis_diferente = (aliq_pis_pad > 0 and aliq_pis_row != aliq_pis_pad and not pis_reduzida)
        cof_diferente = (aliq_cof_pad > 0 and aliq_cof_row != aliq_cof_pad and not cof_reduzida)
        if pis_cred or cof_cred:
            row_fill = green_fill
        elif pis_reduzida or cof_reduzida:
            row_fill = yellow_fill
        elif pis_diferente or cof_diferente:
            row_fill = orange_fill
        else:
            row_fill = fill_base
        for ci, col in enumerate(colunas, start=1):
            val  = row[col]
            cell = ws.cell(row=ri, column=ci, value=val)
            cell.border    = border
            cell.alignment = center if col in cols_num else left
            cell.fill      = row_fill
            if col in cols_num and isinstance(val, float):
                cell.number_format = '#,##0.0000' if ("Aliq" in col or "Padrao" in col) else '#,##0.00'
    tot_row  = len(dados_itens) + 3
    ws.cell(row=tot_row, column=1, value="TOTAL").font = Font(bold=True)
    cols_soma = ["V. Prod.","V. Outro","V. Desc.","BC ICMS","V. ICMS","V. ICMS Deson",
                 "BC IPI","V. IPI","BC II","V. II","BC PIS","V. PIS","BC COFINS","V. COFINS"]
    tot_fill = PatternFill("solid", fgColor="FFF3E0")
    for ci, col in enumerate(colunas, start=1):
        cell = ws.cell(row=tot_row, column=ci)
        cell.fill = tot_fill; cell.border = border
        cell.font = Font(bold=True, size=9)
        if col in cols_soma:
            cell.value = sum(r[col] for r in dados_itens if isinstance(r[col], float))
            cell.number_format = '#,##0.00'; cell.alignment = center
    leg_row = tot_row + 2
    ws.cell(row=leg_row, column=1, value="LEGENDA DE CORES").font = Font(bold=True, color="FF8000", size=10)
    legendas = [
        ("Verde",   green_fill,  "CST convertido para entrada com direito a credito PIS/COFINS"),
        ("Amarelo", yellow_fill, "Aliquota PIS/COFINS REDUZIDA em relacao ao padrao majoritario da nota"),
        ("Laranja", orange_fill, "Aliquota PIS/COFINS DIFERENTE do padrao da nota"),
    ]
    for i, (nome, fill, desc) in enumerate(legendas, start=1):
        c1 = ws.cell(row=leg_row + i, column=1, value=nome)
        c1.fill = fill; c1.border = border; c1.font = Font(bold=True, size=9)
        c2 = ws.cell(row=leg_row + i, column=2, value=desc)
        c2.border = border
        ws.merge_cells(start_row=leg_row+i, start_column=2, end_row=leg_row+i, end_column=6)
    larguras = {
        "Arquivo":22,"NF":10,"Emissao":12,"Fornecedor":30,"Chave NF-e":46,"Item":6,
        "Cod. Produto":18,"Descricao":50,"NCM":12,"CFOP":8,"Qtd":10,"V. Unit.":14,
        "V. Prod.":14,"V. Outro":12,"V. Desc.":12,"CST ICMS":10,"BC ICMS":14,
        "Aliq. ICMS %":12,"V. ICMS":14,"V. ICMS Deson":14,"CST IPI":10,"BC IPI":14,
        "Aliq. IPI %":12,"V. IPI":12,"BC II":14,"V. II":12,"CST PIS (XML)":13,
        "CST PIS (Efet)":13,"BC PIS":14,"Aliq. PIS %":12,"V. PIS":12,"CST COF (XML)":13,
        "CST COF (Efet)":13,"BC COFINS":14,"Aliq. COFINS %":14,"V. COFINS":12,
        "Aliq. PIS Padrao":16,"Aliq. COF Padrao":16,"PIS c/ Credito":14,"COF c/ Credito":14
    }
    for ci, col in enumerate(colunas, start=1):
        ws.column_dimensions[get_column_letter(ci)].width = larguras.get(col, 14)
    ws.row_dimensions[1].height = 20
    ws.row_dimensions[2].height = 28
    ws.freeze_panes = "A3"
    ws2 = wb.create_sheet("Resumo 1020")
    ws2["A1"] = "Resumo das linhas 1020 (agrupado por aliquota)"
    ws2["A1"].font = Font(bold=True, color=laranja, size=11)
    hdr2 = ["Sigla","Base de Calculo","Aliquota %","Valor Imposto","CST Efetivo","Obs"]
    for ci, h in enumerate(hdr2, start=1):
        c = ws2.cell(row=2, column=ci, value=h)
        c.fill = PatternFill("solid", fgColor=cinza_esc)
        c.font = white_font; c.alignment = center; c.border = border
    pis_ag = {}; cof_ag = {}
    for row in dados_itens:
        k = row["Aliq. PIS %"]
        if k not in pis_ag:
            pis_ag[k] = {"bc":0.0,"val":0.0,"cst":row["CST PIS (Efet)"]}
        pis_ag[k]["bc"]  += row["BC PIS"]
        pis_ag[k]["val"] += row["V. PIS"]
        k2 = row["Aliq. COFINS %"]
        if k2 not in cof_ag:
            cof_ag[k2] = {"bc":0.0,"val":0.0,"cst":row["CST COF (Efet)"]}
        cof_ag[k2]["bc"]  += row["BC COFINS"]
        cof_ag[k2]["val"] += row["V. COFINS"]
    ri2 = 3
    for aliq, d in sorted(pis_ag.items()):
        if d["val"] > 0 or d["bc"] > 0:
            cst_desc  = TABELA_CST_PIS_COFINS_ENTRADA.get(d["cst"], d["cst"])
            row_fill2 = green_fill if d["cst"] in ("50","51","52") else alt_fill2
            for ci, v in enumerate(["PIS", d["bc"], aliq, d["val"], d["cst"], cst_desc], start=1):
                c = ws2.cell(row=ri2, column=ci, value=v)
                c.border = border; c.alignment = center; c.fill = row_fill2
                if ci in (2,3,4):
                    c.number_format = '#,##0.0000' if ci == 3 else '#,##0.00'
            ri2 += 1
    for aliq, d in sorted(cof_ag.items()):
        if d["val"] > 0 or d["bc"] > 0:
            cst_desc  = TABELA_CST_PIS_COFINS_ENTRADA.get(d["cst"], d["cst"])
            row_fill2 = green_fill if d["cst"] in ("50","51","52") else alt_fill2
            for ci, v in enumerate(["COFINS", d["bc"], aliq, d["val"], d["cst"], cst_desc], start=1):
                c = ws2.cell(row=ri2, column=ci, value=v)
                c.border = border; c.alignment = center; c.fill = row_fill2
                if ci in (2,3,4):
                    c.number_format = '#,##0.0000' if ci == 3 else '#,##0.00'
            ri2 += 1
    for ci in range(1, 7):
        ws2.column_dimensions[get_column_letter(ci)].width = 22
    ws2.column_dimensions[get_column_letter(6)].width = 60
    ws2.freeze_panes = "A3"
    buf = io.BytesIO(); wb.save(buf); return buf.getvalue()

# ─────────────────────────────────────────────
# REGISTROS
# ─────────────────────────────────────────────
def gerar_registro_0000(cnpj_empresa: str) -> str:
    return pipe_join(["0000", cnpj_empresa])

def gerar_registro_0020(emit, dest=None, is_importacao: bool = False) -> str:
    if is_importacao and dest is not None:
        inscricao   = ""
        razao       = sanitizar_texto_livre(get_text(dest, "nfe:xNome"))[:150].upper()
        fantasia    = razao[:40]
        ender       = dest.find("nfe:enderDest", NS)
        logradouro  = sanitizar_texto_livre(get_text(ender, "nfe:xLgr"))                if ender is not None else ""
        numero      = somente_numeros(get_text(ender, "nfe:nro"))                       if ender is not None else ""
        complemento = sanitizar_texto_livre(get_text(ender, "nfe:xCpl"))               if ender is not None else ""
        bairro      = sanitizar_texto_livre(get_text(ender, "nfe:xBairro"))             if ender is not None else ""
        cod_mun     = ""
        cep_raw     = get_text(ender, "nfe:CEP") if ender is not None else ""
        cep         = "" if cep_raw in ("00000000", "") else cep_raw
        c_pais_xml  = get_text(ender, "nfe:cPais") if ender is not None else ""
        x_pais_xml  = get_text(ender, "nfe:xPais") if ender is not None else ""
        cod_pais    = resolver_codigo_pais_dominio(c_pais_xml, x_pais_xml)
        uf_campo    = "EX"
        ie          = ""
        regime      = "N"
        contrib     = "N"
    else:
        inscricao    = get_text(emit, "nfe:CNPJ")
        razao        = sanitizar_texto_livre(get_text(emit, "nfe:xNome"))[:150].upper()
        fantasia_raw = get_text(emit, "nfe:xFant")
        fantasia     = sanitizar_texto_livre(fantasia_raw)[:40].upper() if fantasia_raw else razao[:40]
        ender        = emit.find("nfe:enderEmit", NS)
        logradouro   = sanitizar_texto_livre(get_text(ender, "nfe:xLgr"))               if ender is not None else ""
        numero       = somente_numeros(get_text(ender, "nfe:nro"))                      if ender is not None else ""
        complemento  = sanitizar_texto_livre(get_text(ender, "nfe:xCpl"))              if ender is not None else ""
        bairro       = sanitizar_texto_livre(get_text(ender, "nfe:xBairro"))            if ender is not None else ""
        cod_mun      = somente_numeros(get_text(ender, "nfe:cMun"))                     if ender is not None else ""
        cep          = get_text(ender, "nfe:CEP")                                       if ender is not None else ""
        uf_campo     = get_text(ender, "nfe:UF")                                        if ender is not None else ""
        cod_pais     = ""
        ie           = get_text(emit, "nfe:IE")
        crt          = get_text(emit, "nfe:CRT")
        regime       = {"1":"M","2":"E","3":"N"}.get(crt, "N")
        contrib      = "S" if ie and ie.upper() not in ("ISENTO","NAO CONTRIBUINTE","") else "N"
    c = [""] * 33
    c[0]="0020"; c[1]=inscricao; c[2]=razao; c[3]=fantasia
    c[4]=logradouro; c[5]=numero; c[6]=complemento; c[7]=bairro
    c[8]=cod_mun; c[9]=uf_campo; c[10]=cod_pais; c[11]=cep
    c[12]=ie; c[13]=""; c[14]=""; c[15]=""
    c[16]=""; c[17]=""; c[18]=DATA_CADASTRO_FIXO; c[19]=""
    c[20]=""; c[21]="N"; c[22]="7"; c[23]=regime
    c[24]=contrib; c[25]=""; c[26]=""; c[27]=""
    c[28]=""; c[29]="N"; c[30]="N"; c[31]=""; c[32]=""
    return pipe_join(c)

def gerar_registro_0100(det, grupo_padrao: int = 0,
                         conta_cfop_map: dict = None) -> str:
    prod = det.find("nfe:prod", NS)
    if prod is None:
        return ""
    cod_prod  = get_text(prod,"nfe:cProd")[:14]
    descricao = sanitizar_texto_livre((get_text(prod,"nfe:xProd") or "")).upper()
    ncm       = get_text(prod,"nfe:NCM")
    unidade   = sanitizar_texto_livre(get_text(prod,"nfe:uCom"))
    val_unit  = get_text(prod,"nfe:vUnCom")
    cest      = get_text(prod,"nfe:CEST")
    cfop      = get_text(prod,"nfe:CFOP")
    imposto   = det.find("nfe:imposto", NS)
    cst_icms  = aliq_icms = aliq_ipi = ""
    if imposto is not None:
        for tp in ["ICMS00","ICMS10","ICMS20","ICMS30","ICMS40","ICMS51","ICMS60",
                   "ICMS70","ICMS90","ICMSSN101","ICMSSN102","ICMSSN201",
                   "ICMSSN202","ICMSSN500","ICMSSN900"]:
            node = imposto.find(f"nfe:ICMS/nfe:{tp}", NS)
            if node is not None:
                cst_icms  = get_text(node,"nfe:CST") or get_text(node,"nfe:CSOSN")
                aliq_icms = fmt_decimal(get_text(node,"nfe:pICMS"))
                break
        ipi_trib = imposto.find("nfe:IPI/nfe:IPITrib", NS)
        if ipi_trib is not None:
            aliq_ipi = fmt_decimal(get_text(ipi_trib,"nfe:pIPI"))
    cfop_final     = cfop[-3:] if len(cfop) >= 3 else cfop
    sped_tipo_item = CFOP_TIPO_SPED.get(cfop_final, "")
    if grupo_padrao > 0:
        cod_grupo = grupo_padrao
    elif sped_tipo_item:
        cod_grupo = SPED_TIPO_PARA_GRUPO.get(sped_tipo_item, 1)
    else:
        g = {"11":2,"12":2,"13":3,"14":3,"15":9,"16":10,"17":11,"20":2,"21":2,"22":3,
             "25":9,"30":2,"31":3,"35":9,"40":2,"41":2,"55":12,"60":2}.get(cfop[:2], 1) if cfop else 1
        if g == 1 and ncm and len(ncm) >= 2:
            g2 = {"84":10,"85":10,"86":10,"87":10,"88":10,"89":10,"90":10,"91":10,"94":10,
                  "28":3,"29":3,"30":3,"31":3,"32":3,"33":3,"34":3,"38":3,"39":3,"40":3,
                  "44":3,"47":3,"48":3,"72":3,"73":3,"74":3,"75":3,"76":3,"82":3,"83":3,
                  "01":2,"02":2,"03":2,"04":2,"07":2,"08":2,"09":2,"10":2,"16":2,"17":2,
                  "18":2,"19":2,"20":2,"21":2,"22":2,"27":2}.get(ncm[:2], 1)
            cod_grupo = g2 if g2 != 1 else g
        else:
            cod_grupo = g
    if conta_cfop_map is None:
        conta_cfop_map = {"3102":"55","3101":"56","outros":""}
    conta_contabil = conta_cfop_map.get(cfop, conta_cfop_map.get("outros",""))
    c = [""] * 91
    c[0]="0100"; c[1]=cod_prod; c[2]=descricao; c[3]=""; c[4]=ncm
    c[5]=""; c[6]=""; c[7]=""; c[8]=str(cod_grupo); c[9]=unidade
    c[10]="N"; c[11]="O"; c[12]=""; c[13]=""; c[14]=""; c[15]="N"
    c[16]=""; c[17]=fmt_decimal(val_unit,3); c[18]=""; c[19]=""
    c[20]=cst_icms; c[21]=aliq_icms; c[22]=aliq_ipi; c[23]="M"; c[24]=""; c[25]="N"
    for i in range(26, 67): c[i]=""
    c[67]=sped_tipo_item; c[68]=""; c[69]=conta_contabil
    for i in range(70, 74): c[i]=""
    c[74]=DATA_CADASTRO_FIXO
    for i in range(75, 88): c[i]=""
    c[88]=cest; c[89]=""; c[90]=""
    return pipe_join(c)

def extrair_pis_cofins(det, importacao: bool = False,
                        aliq_pis_pad: float = 0.0, aliq_cof_pad: float = 0.0,
                        tem_direito_credito: bool = True,
                        aliq_cof_override: float = None) -> dict:
    imposto = det.find("nfe:imposto", NS)
    res = {"cst_e":"","aliq_pis_e":"","aliq_cof_e":"","cst_s":"",
           "aliq_pis_s":"","aliq_cof_s":"","class_trib":"","cst_cof_e":""}
    if imposto is None:
        return res
    pis_node = imposto.find("nfe:PIS", NS)
    if pis_node is not None:
        for pt in ["PISAliq","PISQtde","PISNT","PISOutr"]:
            pn = pis_node.find(f"nfe:{pt}", NS)
            if pn is not None:
                cst_xml       = str(get_text(pn,"nfe:CST")).strip().zfill(2)
                aliq          = get_text(pn,"nfe:pPIS") or get_text(pn,"nfe:vAliqProd")
                res["cst_e"]      = obter_cst_entrada(cst_xml, tem_direito_credito)
                res["aliq_pis_e"] = fmt_decimal(aliq, 4)
                break
    cof_node = imposto.find("nfe:COFINS", NS)
    if cof_node is not None:
        for ct in ["COFINSAliq","COFINSQtde","COFINSNT","COFINSOutr"]:
            cn = cof_node.find(f"nfe:{ct}", NS)
            if cn is not None:
                cst_xml  = str(get_text(cn,"nfe:CST")).strip().zfill(2)
                aliq_raw = get_text(cn,"nfe:pCOFINS") or get_text(cn,"nfe:vAliqProd")
                if (aliq_cof_override is not None
                        and abs(safe_float(aliq_raw) - 10.25) < 0.001):
                    res["aliq_cof_e"] = fmt_decimal(str(aliq_cof_override), 4)
                else:
                    res["aliq_cof_e"] = fmt_decimal(aliq_raw, 4)
                res["cst_cof_e"] = obter_cst_entrada(cst_xml, tem_direito_credito)
                break
    res["cst_s"]      = CST_ENTRADA_PARA_SAIDA.get(res["cst_e"], "")
    res["aliq_pis_s"] = res["aliq_pis_e"]
    res["aliq_cof_s"] = res["aliq_cof_e"]
    ibs_node = imposto.find("nfe:IBSCBS", NS)
    if ibs_node is not None:
        res["class_trib"] = get_text(ibs_node,"nfe:cClassTrib")
    return res

def gerar_registro_0110(det, importacao: bool = False,
                         aliq_pis_pad: float = 0.0, aliq_cof_pad: float = 0.0,
                         tem_direito_credito: bool = True,
                         aliq_cof_override: float = None) -> str:
    pc = extrair_pis_cofins(det, importacao=importacao,
                             aliq_pis_pad=aliq_pis_pad, aliq_cof_pad=aliq_cof_pad,
                             tem_direito_credito=tem_direito_credito,
                             aliq_cof_override=aliq_cof_override)
    ct = pc["class_trib"]
    vinculo_credito = "08" if importacao else ""
    c = [""] * 70
    c[0]="0110"; c[1]="Inicial"
    c[2]=pc["cst_e"]; c[3]=vinculo_credito
    c[4]="01"; c[5]="N"; c[6]="N"; c[7]=pc["aliq_pis_e"]; c[8]=pc["aliq_cof_e"]
    c[9]="N"; c[10]="N"; c[11]=""; c[12]=""; c[13]=""; c[14]=""
    c[15]=pc["cst_s"]; c[16]="N"; c[17]=""; c[18]=""; c[19]=""
    c[20]="N"; c[21]=pc["aliq_pis_s"]; c[22]=pc["aliq_cof_s"]
    c[23]="N"; c[24]="N"
    for i in range(25,40): c[i]=""
    c[40]="N"; c[41]="N"; c[42]="N"; c[43]=""; c[44]="N"; c[45]=""; c[46]="N"
    for i in range(47,66): c[i]=""
    c[66]=ct; c[67]=ct; c[68]="N"; c[69]="N"
    return pipe_join(c)

def gerar_registro_1000(nfe_root, cnpj_empresa: str,
                        acumulador: str = "1157", especie: str = "36",
                        importacao: bool = False,
                        aliq_cof_override: float = None) -> str:
    ide   = nfe_root.find("nfe:infNFe/nfe:ide", NS)
    emit  = nfe_root.find("nfe:infNFe/nfe:emit", NS)
    total = nfe_root.find("nfe:infNFe/nfe:total/nfe:ICMSTot", NS)
    if importacao:
        cnpj_forn = ""; ie_forn = ""
    else:
        cnpj_forn = get_text(emit, "nfe:CNPJ") if emit is not None else ""
        ie_forn   = get_text(emit, "nfe:IE")   if emit is not None else ""
    emitente_nf = "P" if importacao else "T"
    nNF      = get_text(ide, "nfe:nNF")
    serie    = get_text(ide, "nfe:serie")
    dhEmi    = fmt_date(get_text(ide, "nfe:dhEmi"))
    c_mun_fg = get_text(ide, "nfe:cMunFG")
    det_list   = nfe_root.findall("nfe:infNFe/nfe:det", NS)
    cfop_first = get_text(det_list[0].find("nfe:prod", NS), "nfe:CFOP") if det_list else ""
    v_nf     = fmt_valor(get_text(total, "nfe:vNF"))
    v_pis    = fmt_valor(get_text(total, "nfe:vPIS"))
    v_cofins = fmt_valor(get_text(total, "nfe:vCOFINS"))
    if aliq_cof_override is not None:
        ajuste_cofins = 0.0
        for det in det_list:
            cn = localizar_grupo_cofins(det)
            if cn is None:
                continue
            v_cof_xml = get_text(cn, "nfe:vCOFINS")
            _, v_cof_novo, aplicado = aplicar_override_cofins(
                get_text(cn, "nfe:pCOFINS") or get_text(cn, "nfe:vAliqProd"),
                get_text(cn, "nfe:vBC"), v_cof_xml, aliq_cof_override)
            if aplicado:
                ajuste_cofins += v_cof_novo - safe_float(v_cof_xml)
        v_cofins = fmt_valor(str(round(
            safe_float(get_text(total, "nfe:vCOFINS")) + ajuste_cofins, 2)))
    v_ipi    = fmt_valor(get_text(total, "nfe:vIPI"))
    v_st     = fmt_valor(get_text(total, "nfe:vST"))
    v_prod   = fmt_valor(get_text(total, "nfe:vProd"))
    v_frete  = fmt_valor(get_text(total, "nfe:vFrete"))
    v_seg    = fmt_valor(get_text(total, "nfe:vSeg"))
    v_outro  = fmt_valor(get_text(total, "nfe:vOutro"))
    v_icms_d = fmt_valor(get_text(total, "nfe:vICMSDeson"))
    chave = extrair_chave_nfe(nfe_root)
    transp        = nfe_root.find("nfe:infNFe/nfe:transp", NS)
    mod_frete_cod = get_text(transp, "nfe:modFrete")
    mod_frete     = MOD_FRETE_DOMINIO.get(mod_frete_cod, "C")
    inf_adic  = nfe_root.find("nfe:infNFe/nfe:infAdic", NS)
    obs_fisco = ""
    if inf_adic is not None:
        obs_fisco = sanitizar_texto_livre(get_text(inf_adic, "nfe:infAdFisco"))[:300]
    n_di = ""
    if det_list:
        di_node = det_list[0].find("nfe:prod/nfe:DI", NS)
        if di_node is not None:
            n_di = get_text(di_node, "nfe:nDI")
    c = [""] * 98
    c[0]="1000"; c[1]=especie; c[2]=cnpj_forn; c[3]=""; c[4]=acumulador
    c[5]=cfop_first; c[6]=""; c[7]=nNF; c[8]=serie; c[9]=""
    c[10]=dhEmi; c[11]=dhEmi; c[12]=v_nf; c[13]=""; c[14]=obs_fisco
    c[15]=mod_frete; c[16]=emitente_nf
    c[17]=""; c[18]=""; c[19]=""; c[20]=""; c[21]=""; c[22]=""; c[23]=""; c[24]=""
    c[25]=v_frete; c[26]=v_seg; c[27]=v_outro; c[28]=v_pis; c[29]=""
    c[30]=v_cofins; c[31]=""; c[32]=""; c[33]=""; c[34]=""
    c[35]=""; c[36]=""; c[37]=""; c[38]=v_prod; c[39]=c_mun_fg
    c[40]="0"; c[41]=""; c[42]=""; c[43]=ie_forn; c[44]=""
    c[45]=""; c[46]=""; c[47]=""; c[48]=""; c[49]=""
    c[50]=""; c[51]=n_di; c[52]="N"; c[53]=chave; c[54]=""
    c[55]=""; c[56]=""; c[57]=""; c[58]=""
    c[59]="1" if importacao else ""
    c[60]=""; c[61]=""; c[62]=""; c[63]=""; c[64]=""
    c[65]=""; c[66]=""; c[67]=""; c[68]=""
    c[69]="1" if importacao else ""
    c[70]=""; c[71]=""; c[72]=""; c[73]=""; c[74]=""
    c[75]=""; c[76]=""; c[77]=""; c[78]=""; c[79]=""
    c[80]=""; c[81]=""; c[82]=""; c[83]=""; c[84]=""
    c[85]=""; c[86]=""; c[87]=""; c[88]=""
    c[89]=v_ipi; c[90]=v_st; c[91]=""; c[92]=""; c[93]=""
    c[94]=""; c[95]=""; c[96]=v_icms_d; c[97]=""
    return pipe_join(c)

def gerar_registros_1010(nfe_root) -> list:
    linhas = []
    inf_adic = nfe_root.find("nfe:infNFe/nfe:infAdic", NS)
    if inf_adic is None:
        return linhas
    for txt_raw, cod in [
        (get_text(inf_adic, "nfe:infAdFisco"), "1"),
        (get_text(inf_adic, "nfe:infCpl"),     "2"),
    ]:
        if txt_raw:
            txt = sanitizar_texto_livre(txt_raw)
            for bloco in [txt[i:i+300] for i in range(0, len(txt), 300)]:
                linhas.append(pipe_join(["1010", cod, bloco]))
    return linhas

def gerar_registros_1015(nfe_root) -> list:
    linhas = []
    inf_adic = nfe_root.find("nfe:infNFe/nfe:infAdic", NS)
    if inf_adic is None:
        return linhas
    for txt_raw, cod in [
        (get_text(inf_adic, "nfe:infAdFisco"), "1"),
        (get_text(inf_adic, "nfe:infCpl"),     "2"),
    ]:
        if txt_raw:
            txt = sanitizar_texto_livre(txt_raw)
            for bloco in [txt[i:i+300] for i in range(0, len(txt), 300)]:
                linhas.append(pipe_join(["1015", cod, bloco]))
    return linhas

def gerar_registros_1020(nfe_root, importacao: bool = False,
                          aliq_cof_override: float = None) -> list:
    total    = nfe_root.find("nfe:infNFe/nfe:total/nfe:ICMSTot", NS)
    det_list = nfe_root.findall("nfe:infNFe/nfe:det", NS)
    v_nf     = fmt_valor(get_text(total,"nfe:vNF"))
    linhas   = []
    def r1020(cod, perc_red="", base="", aliq="", valor="", isentas="", outras="",
              v_ipi_r="", v_st_r="", v_cont="", cod_rec="", nao_trib="", parc_red="",
              aliq_int="", nat_rend="", tipo_ded="", tipo_isen="", descricao=""):
        return pipe_join(["1020", cod, perc_red, base, aliq, valor, isentas, outras,
                          v_ipi_r, v_st_r, v_cont, cod_rec, nao_trib, parc_red,
                          aliq_int, nat_rend, tipo_ded, tipo_isen, descricao])
    icms_por_aliq = {}
    for det in det_list:
        imp = det.find("nfe:imposto", NS)
        if imp is None: continue
        for tp in ["ICMS00","ICMS10","ICMS20","ICMS30","ICMS40","ICMS51","ICMS60",
                   "ICMS70","ICMS90","ICMSSN101","ICMSSN102","ICMSSN201",
                   "ICMSSN202","ICMSSN500","ICMSSN900"]:
            node = imp.find(f"nfe:ICMS/nfe:{tp}", NS)
            if node is not None:
                aliq_str = get_text(node,"nfe:pICMS") or "0"
                bc    = safe_float(get_text(node,"nfe:vBC"))
                valor = safe_float(get_text(node,"nfe:vICMS"))
                deson = safe_float(get_text(node,"nfe:vICMSDeson"))
                if aliq_str not in icms_por_aliq:
                    icms_por_aliq[aliq_str] = {"bc":0.0,"valor":0.0,"deson":0.0,
                                               "ipi":0.0,"st":0.0,"prod":0.0}
                icms_por_aliq[aliq_str]["bc"]    += bc
                icms_por_aliq[aliq_str]["valor"] += valor
                icms_por_aliq[aliq_str]["deson"] += deson
                icms_por_aliq[aliq_str]["ipi"]   += safe_float(
                    get_text(imp.find("nfe:IPI/nfe:IPITrib", NS), "nfe:vIPI"))
                icms_por_aliq[aliq_str]["st"]    += safe_float(get_text(node, "nfe:vICMSST"))
                icms_por_aliq[aliq_str]["prod"]  += safe_float(
                    get_text(det.find("nfe:prod", NS), "nfe:vProd"))
                break
    chaves_icms = [k for k, d in sorted(icms_por_aliq.items(), key=lambda x: safe_float(x[0]))
                   if d["valor"] > 0 or d["bc"] > 0]
    def ratear(campo: str, total_nota: float) -> dict:
        # Cada linha de ICMS recebe o valor dos seus itens; a primeira recebe o
        # restante do total da nota, para que a soma das linhas feche com o total.
        rateio = {k: round(icms_por_aliq[k][campo], 2) for k in chaves_icms}
        if chaves_icms:
            rateio[chaves_icms[0]] = round(
                total_nota - sum(rateio[k] for k in chaves_icms[1:]), 2)
        return rateio
    v_ipi_tot_f = safe_float(get_text(total,"nfe:vIPI"))
    ipi_rateio  = ratear("ipi",  v_ipi_tot_f)
    st_rateio   = ratear("st",   safe_float(get_text(total,"nfe:vST")))
    prod_rateio = ratear("prod", safe_float(get_text(total,"nfe:vProd")))
    modo_outras = ""
    if importacao:
        if v_ipi_tot_f > 0:
            modo_outras = "ipi"
        elif detectar_ipi_zero_nao_isento(nfe_root):
            modo_outras = "prod"
    for aliq_str in chaves_icms:
        dados = icms_por_aliq[aliq_str]
        if modo_outras == "ipi":
            outras_icms = fmt_valor(ipi_rateio[aliq_str]) if ipi_rateio[aliq_str] > 0 else ""
        elif modo_outras == "prod":
            outras_icms = fmt_valor(prod_rateio[aliq_str])
        else:
            outras_icms = ""
        linhas.append(r1020(1,
            base=fmt_valor(str(dados["bc"])),
            aliq=fmt_decimal(aliq_str),
            valor=fmt_valor(str(dados["valor"])),
            outras=outras_icms,
            v_ipi_r="" if outras_icms else fmt_valor(ipi_rateio[aliq_str]),
            v_st_r=fmt_valor(st_rateio[aliq_str]), v_cont=v_nf))
    ipi_por_aliq = {}
    ipi_isentas  = 0.0
    for det in det_list:
        imp = det.find("nfe:imposto", NS)
        if imp is None: continue
        ipi_trib = imp.find("nfe:IPI/nfe:IPITrib", NS)
        ipi_nt   = imp.find("nfe:IPI/nfe:IPINT", NS)
        if ipi_trib is not None:
            chave_aliq = f"{safe_float(get_text(ipi_trib,'nfe:pIPI')):.4f}"
            bc    = safe_float(get_text(ipi_trib,"nfe:vBC"))
            valor = safe_float(get_text(ipi_trib,"nfe:vIPI"))
            if chave_aliq not in ipi_por_aliq:
                ipi_por_aliq[chave_aliq] = {"bc":0.0,"valor":0.0}
            ipi_por_aliq[chave_aliq]["bc"]    += bc
            ipi_por_aliq[chave_aliq]["valor"] += valor
        elif ipi_nt is not None:
            ipi_isentas += safe_float(get_text(det.find("nfe:prod",NS),"nfe:vProd"))
    if ipi_isentas > 0:
        linhas.append(r1020(2,
            base=fmt_valor("0"),
            isentas=fmt_valor(str(ipi_isentas)), v_cont=v_nf))
    for aliq_str, dados in sorted(ipi_por_aliq.items(), key=lambda x: safe_float(x[0])):
        aliq_f = safe_float(aliq_str)
        if dados["valor"] > 0 or (dados["bc"] > 0 and aliq_f > 0):
            linhas.append(r1020(2,
                base=fmt_valor(str(dados["bc"])),
                aliq=fmt_decimal(aliq_str),
                valor=fmt_valor(str(dados["valor"])), v_cont=v_nf))
    pis_por_aliq = {}
    for det in det_list:
        imp = det.find("nfe:imposto", NS)
        if imp is None: continue
        pis_node = imp.find("nfe:PIS", NS)
        if pis_node is not None:
            for pt in ["PISAliq","PISQtde","PISNT","PISOutr"]:
                pn = pis_node.find(f"nfe:{pt}", NS)
                if pn is not None:
                    aliq_str = get_text(pn,"nfe:pPIS") or get_text(pn,"nfe:vAliqProd") or "0"
                    bc    = safe_float(get_text(pn,"nfe:vBC"))
                    valor = safe_float(get_text(pn,"nfe:vPIS"))
                    if aliq_str not in pis_por_aliq:
                        pis_por_aliq[aliq_str] = {"bc":0.0,"valor":0.0}
                    pis_por_aliq[aliq_str]["bc"]    += bc
                    pis_por_aliq[aliq_str]["valor"] += valor
                    break
    for aliq_str, dados in sorted(pis_por_aliq.items(), key=lambda x: safe_float(x[0])):
        if dados["valor"] > 0 or dados["bc"] > 0:
            linhas.append(r1020(4,
                base=fmt_valor(str(dados["bc"])),
                aliq=fmt_decimal(aliq_str,4),
                valor=fmt_valor(str(dados["valor"])), v_cont=v_nf))
    cof_por_aliq = {}
    for det in det_list:
        imp = det.find("nfe:imposto", NS)
        if imp is None: continue
        cof_node = imp.find("nfe:COFINS", NS)
        if cof_node is not None:
            for ct in ["COFINSAliq","COFINSQtde","COFINSNT","COFINSOutr"]:
                cn = cof_node.find(f"nfe:{ct}", NS)
                if cn is not None:
                    aliq_raw = get_text(cn,"nfe:pCOFINS") or get_text(cn,"nfe:vAliqProd") or "0"
                    bc       = safe_float(get_text(cn,"nfe:vBC"))
                    if (aliq_cof_override is not None
                            and abs(safe_float(aliq_raw) - 10.25) < 0.001):
                        chave_aliq = str(aliq_cof_override)
                        valor      = round(bc * aliq_cof_override / 100.0, 2)
                    else:
                        chave_aliq = aliq_raw
                        valor      = safe_float(get_text(cn,"nfe:vCOFINS"))
                    if chave_aliq not in cof_por_aliq:
                        cof_por_aliq[chave_aliq] = {"bc":0.0,"valor":0.0}
                    cof_por_aliq[chave_aliq]["bc"]    += bc
                    cof_por_aliq[chave_aliq]["valor"] += valor
                    break
    for aliq_str, dados in sorted(cof_por_aliq.items(), key=lambda x: safe_float(x[0])):
        if dados["valor"] > 0 or dados["bc"] > 0:
            linhas.append(r1020(5,
                base=fmt_valor(str(dados["bc"])),
                aliq=fmt_decimal(aliq_str,4),
                valor=fmt_valor(str(dados["valor"])), v_cont=v_nf))
    for aliq_str, dados in sorted(icms_por_aliq.items(), key=lambda x: safe_float(x[0])):
        if dados["deson"] > 0:
            linhas.append(r1020(45,
                base=fmt_valor(str(dados["bc"])),
                aliq=fmt_decimal(aliq_str),
                valor=fmt_valor(str(dados["deson"])), v_cont=v_nf))
    v_pis_tot    = get_text(total,"nfe:vPIS")
    v_cofins_tot = get_text(total,"nfe:vCOFINS")
    bc_pis_total = bc_cof_total = 0.0
    for det in det_list:
        imp = det.find("nfe:imposto", NS)
        if imp is None: continue
        for pt in ["PISAliq","PISQtde","PISNT","PISOutr"]:
            pn = imp.find(f"nfe:PIS/nfe:{pt}", NS)
            if pn is not None:
                try: bc_pis_total += float(get_text(pn,"nfe:vBC") or "0")
                except ValueError: pass
                break
        for ct in ["COFINSAliq","COFINSQtde","COFINSNT","COFINSOutr"]:
            cn = imp.find(f"nfe:COFINS/nfe:{ct}", NS)
            if cn is not None:
                try: bc_cof_total += float(get_text(cn,"nfe:vBC") or "0")
                except ValueError: pass
                break
    if v_pis_tot and safe_float(v_pis_tot) > 0:
        linhas.append(r1020(133,
            base=fmt_valor(str(bc_pis_total)),
            valor=fmt_valor(v_pis_tot), v_cont=v_nf))
    # 134 = COFINS-Importacao paga no desembaraco: sempre o valor do XML (com adicional).
    if v_cofins_tot and safe_float(v_cofins_tot) > 0:
        linhas.append(r1020(134,
            base=fmt_valor(str(bc_cof_total)),
            valor=fmt_valor(v_cofins_tot), v_cont=v_nf))
    return linhas

def gerar_registro_1030(det, seq: int, importacao: bool = False,
                         aliq_pis_pad: float = 0.0, aliq_cof_pad: float = 0.0,
                         tem_direito_credito: bool = True,
                         aliq_cof_override: float = None) -> str:
    prod    = det.find("nfe:prod", NS)
    imposto = det.find("nfe:imposto", NS)
    if prod is None:
        return ""
    cod_prod = get_text(prod,"nfe:cProd")[:14]
    qtd      = fmt_decimal(get_text(prod,"nfe:qCom"), 2)
    v_prod   = get_text(prod,"nfe:vProd")
    v_outro  = get_text(prod,"nfe:vOutro")
    v_desc   = get_text(prod,"nfe:vDesc")
    cfop     = get_text(prod,"nfe:CFOP")
    unidade  = sanitizar_texto_livre(get_text(prod,"nfe:uCom"))
    v_unit   = get_text(prod,"nfe:vUnCom")
    cest     = get_text(prod,"nfe:CEST")
    v_frete_item = fmt_valor(get_text(prod, "nfe:vFrete"))
    v_seg_item   = fmt_valor(get_text(prod, "nfe:vSeg"))
    di_node = prod.find("nfe:DI", NS)
    n_di = tratar_numero_di(get_text(di_node, "nfe:nDI")) if di_node is not None else ""
    d_di = fmt_date(get_text(di_node,"nfe:dDI"))          if di_node is not None else ""
    icms_node = None
    v_bc_icms = aliq_icms = v_icms = cst_icms = v_icms_des = v_bc_st = ""
    mot_des_icms = ""
    v_ipi = aliq_ipi = cst_ipi = ""
    v_pis = aliq_pis = cst_pis_xml = bc_pis = ""
    v_cof = aliq_cof = cst_cof_xml = bc_cof = ""
    ibs_class_trib = ibs_bc = ibs_aliq = ibs_val = ""
    cbs_class_trib = cbs_bc = cbs_aliq = cbs_val = ""
    if imposto is not None:
        for tp in ["ICMS00","ICMS10","ICMS20","ICMS30","ICMS40","ICMS51","ICMS60",
                   "ICMS70","ICMS90","ICMSSN101","ICMSSN102","ICMSSN201",
                   "ICMSSN202","ICMSSN500","ICMSSN900"]:
            node = imposto.find(f"nfe:ICMS/nfe:{tp}", NS)
            if node is not None:
                icms_node = node; break
        if icms_node is not None:
            v_bc_icms    = fmt_valor(get_text(icms_node,"nfe:vBC"))
            aliq_icms    = fmt_decimal(get_text(icms_node,"nfe:pICMS"))
            v_icms       = fmt_valor(get_text(icms_node,"nfe:vICMS"))
            cst_icms     = get_text(icms_node,"nfe:CST") or get_text(icms_node,"nfe:CSOSN")
            v_icms_des   = fmt_valor(get_text(icms_node,"nfe:vICMSDeson"))
            v_bc_st      = fmt_valor(get_text(icms_node,"nfe:vBCST"))
            mot_des_icms = get_text(icms_node,"nfe:motDesICMS") or ""
        ipi_trib = imposto.find("nfe:IPI/nfe:IPITrib", NS)
        ipi_nt   = imposto.find("nfe:IPI/nfe:IPINT", NS)
        if ipi_trib is not None:
            v_ipi    = fmt_valor(get_text(ipi_trib,"nfe:vIPI"))
            aliq_ipi = fmt_decimal(get_text(ipi_trib,"nfe:pIPI"))
            cst_ipi  = get_text(ipi_trib,"nfe:CST")
        elif ipi_nt is not None:
            v_ipi    = "0,00"
            aliq_ipi = "0,00"
            cst_ipi  = get_text(ipi_nt,"nfe:CST")
        pis_node = imposto.find("nfe:PIS", NS)
        if pis_node is not None:
            for pt in ["PISAliq","PISQtde","PISNT","PISOutr"]:
                pn = pis_node.find(f"nfe:{pt}", NS)
                if pn is not None:
                    cst_pis_xml = str(get_text(pn,"nfe:CST")).strip().zfill(2)
                    aliq_raw    = get_text(pn,"nfe:pPIS") or get_text(pn,"nfe:vAliqProd")
                    v_pis       = fmt_valor(get_text(pn,"nfe:vPIS"))
                    aliq_pis    = fmt_decimal(aliq_raw, 4)
                    bc_pis      = fmt_valor(get_text(pn,"nfe:vBC"))
                    break
        cof_node = imposto.find("nfe:COFINS", NS)
        if cof_node is not None:
            for ct in ["COFINSAliq","COFINSQtde","COFINSNT","COFINSOutr"]:
                cn = cof_node.find(f"nfe:{ct}", NS)
                if cn is not None:
                    cst_cof_xml = str(get_text(cn,"nfe:CST")).strip().zfill(2)
                    aliq_raw    = get_text(cn,"nfe:pCOFINS") or get_text(cn,"nfe:vAliqProd")
                    bc_cof_raw  = get_text(cn,"nfe:vBC")
                    bc_cof      = fmt_valor(bc_cof_raw)
                    if (aliq_cof_override is not None
                            and abs(safe_float(aliq_raw) - 10.25) < 0.001):
                        aliq_cof = fmt_decimal(str(aliq_cof_override), 4)
                        v_cof    = fmt_valor(
                            str(round(safe_float(bc_cof_raw) * aliq_cof_override / 100.0, 2))
                        )
                    else:
                        aliq_cof = fmt_decimal(aliq_raw, 4)
                        v_cof    = fmt_valor(get_text(cn,"nfe:vCOFINS"))
                    break
        ibs_node = imposto.find("nfe:IBSCBS", NS)
        if ibs_node is not None:
            ibs_class_trib = get_text(ibs_node,"nfe:cClassTrib")
            cbs_class_trib = ibs_class_trib
            gibs = ibs_node.find("nfe:gIBSCBS", NS)
            if gibs is not None:
                ibs_bc = fmt_valor(get_text(gibs,"nfe:vBC"))
                cbs_bc = ibs_bc
                guf  = gibs.find("nfe:gIBSUF", NS)
                gmun = gibs.find("nfe:gIBSMun", NS)
                if guf is not None or gmun is not None:
                    p_ibs = safe_float(get_text(guf,"nfe:pIBSUF")) + safe_float(get_text(gmun,"nfe:pIBSMun"))
                    v_ibs = safe_float(get_text(guf,"nfe:vIBSUF")) + safe_float(get_text(gmun,"nfe:vIBSMun"))
                    ibs_aliq = fmt_decimal(str(round(p_ibs, 4)))
                    ibs_val  = fmt_valor(str(round(v_ibs, 2)))
                gcbs = gibs.find("nfe:gCBS", NS)
                if gcbs is not None:
                    cbs_aliq = fmt_decimal(get_text(gcbs,"nfe:pCBS"))
                    cbs_val  = fmt_valor(get_text(gcbs,"nfe:vCBS"))
    cst_pis_ef = obter_cst_entrada(cst_pis_xml, tem_direito_credito)
    cst_cof_ef = obter_cst_entrada(cst_cof_xml, tem_direito_credito)
    try:
        vp = float(v_prod or "0")
        vi = float(get_text(imposto.find("nfe:IPI/nfe:IPITrib",NS) if imposto else None,
                            "nfe:vIPI") or "0") if imposto else 0.0
        v_total = fmt_valor(str(vp + vi))
    except (ValueError, TypeError):
        v_total = fmt_valor(v_prod)
    vinculo_pis = "08" if importacao else ""
    vinculo_cof = "08" if importacao else ""
    mot_des_campo = ""
    if v_icms_des and safe_float(v_icms_des.replace(",",".")) > 0:
        mot_des_campo = mot_des_icms if mot_des_icms else "9"
    c = [""] * 111
    c[0]="1030"; c[1]=cod_prod; c[2]=qtd; c[3]=v_total; c[4]=v_ipi
    c[5]=fmt_valor(v_prod); c[6]="1"; c[7]=d_di; c[8]=n_di; c[9]=cst_icms
    c[10]=fmt_valor(v_prod); c[11]=fmt_valor(v_desc); c[12]=v_bc_icms
    c[13]=v_bc_st; c[14]=aliq_icms; c[15]=""; c[16]=""
    c[17]=v_frete_item; c[18]=v_seg_item
    c[19]=fmt_valor(v_outro); c[20]=""; c[21]=v_icms; c[22]=""; c[23]=""
    c[24]=""; c[25]=""; c[26]=fmt_decimal(v_unit,6); c[27]=""; c[28]=cst_ipi
    c[29]=aliq_ipi; c[30]=""; c[31]=""; c[32]=""; c[33]=cfop; c[34]=""
    c[35]=aliq_pis; c[36]=v_pis; c[37]=aliq_cof; c[38]=v_cof
    c[39]=fmt_valor(v_prod); c[40]=cst_pis_ef; c[41]=bc_pis
    c[42]=cst_cof_ef; c[43]=bc_cof
    c[44]=""; c[45]=""; c[46]=""; c[47]=""
    c[48]=""; c[49]=""; c[50]=""; c[51]=""; c[52]=""; c[53]=""; c[54]=""
    c[55]="S"; c[56]=unidade; c[57]=""; c[58]=""; c[59]=fmt_valor(v_prod)
    c[60]=""; c[61]=""; c[62]=""; c[63]=""; c[64]=""; c[65]=""; c[66]=""
    c[67]=""; c[68]=""; c[69]=""; c[70]=""
    c[71]=vinculo_pis; c[72]=vinculo_cof
    c[73]=""; c[74]=""; c[75]=""; c[76]=""; c[77]=""; c[78]=""; c[79]=""
    c[80]=""; c[81]=""; c[82]=""; c[83]=""; c[84]=""; c[85]=""; c[86]=""
    c[87]=""; c[88]=""; c[89]=""; c[90]=cest; c[91]=""; c[92]=""; c[93]=""
    c[94]=""; c[95]=""
    c[96]=v_icms_des
    c[97]=mot_des_campo
    c[98]=""; c[99]=""
    c[100]=""; c[101]=""; c[102]=""
    c[103]=ibs_class_trib; c[104]=ibs_bc; c[105]=ibs_aliq; c[106]=ibs_val
    c[107]=cbs_class_trib; c[108]=cbs_bc; c[109]=cbs_aliq; c[110]=cbs_val
    return pipe_join(c)

def gerar_registro_1097(nfe_root) -> str:
    transp = nfe_root.find("nfe:infNFe/nfe:transp", NS)
    if transp is None:
        return ""
    mod_frete_cod = get_text(transp,"nfe:modFrete")
    mod_frete     = MOD_FRETE_DOMINIO.get(mod_frete_cod, "C")
    frete_conta   = "E" if mod_frete == "C" else "D"
    det_list = nfe_root.findall("nfe:infNFe/nfe:det", NS)
    tp_via = ""
    if det_list:
        di_node = det_list[0].find("nfe:prod/nfe:DI", NS)
        if di_node is not None:
            tp_via = get_text(di_node,"nfe:tpViaTransp")
    transporta   = transp.find("nfe:transporta", NS)
    cnpj_transp  = get_text(transporta,"nfe:CNPJ")                                  if transporta is not None else ""
    razao_transp = sanitizar_texto_livre(get_text(transporta,"nfe:xNome"))           if transporta is not None else ""
    ie_transp    = get_text(transporta,"nfe:IE")                                     if transporta is not None else ""
    end_transp   = sanitizar_texto_livre(get_text(transporta,"nfe:xEnder"))          if transporta is not None else ""
    uf_transp    = get_text(transporta,"nfe:UF")                                     if transporta is not None else ""
    cmun_transp  = get_text(transporta,"nfe:cMun")                                   if transporta is not None else ""
    cidade_cod   = somente_numeros(cmun_transp) if cmun_transp else ""
    tipo_insc    = "1" if cnpj_transp else ""
    vol    = transp.find("nfe:vol", NS)
    q_vol  = get_text(vol,"nfe:qVol")  if vol is not None else ""
    esp_vol= get_text(vol,"nfe:esp")   if vol is not None else ""
    marca  = get_text(vol,"nfe:marca") if vol is not None else ""
    peso_l = fmt_decimal(get_text(vol,"nfe:pesoL"),3) if vol is not None else ""
    peso_b = fmt_decimal(get_text(vol,"nfe:pesoB"),3) if vol is not None else ""
    return pipe_join([
        "1097", mod_frete, tp_via, frete_conta, "", "", "", "", "", "",
        razao_transp[:150] if razao_transp else "",
        tipo_insc, cnpj_transp, ie_transp, end_transp,
        "", "", "", cidade_cod, uf_transp, "",
        q_vol, esp_vol, marca, "", peso_l, peso_b,
        "E", "", "", "", "D", "", "", "",
    ])

def gerar_registro_1150(ct, bc, aliq, valor) -> str:
    return pipe_join(["1150", ct, bc, aliq, valor])

def gerar_registro_1151(ct, bc, aliq, valor) -> str:
    return pipe_join(["1151", ct, bc, aliq, valor])

# ─────────────────────────────────────────────
# CONVERSOR PRINCIPAL
# ─────────────────────────────────────────────
def converter_xml(xml_content: bytes, cnpj_fallback: str = "",
                  acumulador: str = "1157", especie: str = "36",
                  incluir_0000: bool = True, incluir_0020: bool = True,
                  incluir_0100: bool = True, incluir_0110: bool = True,
                  incluir_1010: bool = True, incluir_1015: bool = False,
                  incluir_1097: bool = True, grupo_padrao: int = 0,
                  tem_direito_credito: bool = True,
                  conta_cfop_map: dict = None,
                  aliq_cof_override: float = None) -> tuple:
    root, erro = parse_xml_seguro(xml_content)
    if root is None:
        return "", {"erro": erro}, []
    nfe = normalizar_nfe_root(root)
    importacao = is_nota_importacao(nfe)
    cnpj_empresa, origem_cnpj = extrair_cnpj_empresa(nfe, cnpj_fallback)
    if not cnpj_empresa:
        return "", {"erro": "CNPJ nao encontrado. Verifique o XML."}, []
    aliq_pis_pad, aliq_cof_pad = calcular_aliquotas_padrao_nota(nfe, aliq_cof_override)
    lines    = []
    det_list = nfe.findall("nfe:infNFe/nfe:det", NS)
    emit     = nfe.find("nfe:infNFe/nfe:emit", NS)
    dest_node= nfe.find("nfe:infNFe/nfe:dest", NS)
    ide      = nfe.find("nfe:infNFe/nfe:ide", NS)
    total    = nfe.find("nfe:infNFe/nfe:total/nfe:ICMSTot", NS)
    if importacao and dest_node is not None:
        nome_forn        = get_text(dest_node, "nfe:xNome")
        uf_forn          = "EX"
        ender_dest       = dest_node.find("nfe:enderDest", NS)
        c_pais_xml       = get_text(ender_dest, "nfe:cPais") if ender_dest is not None else ""
        x_pais_xml       = get_text(ender_dest, "nfe:xPais") if ender_dest is not None else ""
        cod_pais_dominio = resolver_codigo_pais_dominio(c_pais_xml, x_pais_xml)
    else:
        nome_forn        = get_text(emit, "nfe:xNome") if emit is not None else ""
        uf_forn          = ""
        cod_pais_dominio = ""
        if emit is not None:
            ender_e = emit.find("nfe:enderEmit", NS)
            uf_forn = get_text(ender_e, "nfe:UF") if ender_e is not None else ""
    chave_resumo = extrair_chave_nfe(root)
    resumo = {
        "nNF":            get_text(ide, "nfe:nNF"),
        "Emitente":       get_text(emit, "nfe:xNome") if emit is not None else "",
        "CNPJ Emit":      get_text(emit, "nfe:CNPJ")  if emit is not None else "",
        "Fornecedor":     nome_forn,
        "UF Forn":        uf_forn,
        "CNPJ Empresa":   cnpj_empresa,
        "Origem CNPJ":    origem_cnpj,
        "Importacao":     "Sim" if importacao else "Nao",
        "Emitente NF":    "P (Proprio)" if importacao else "T (Terceiros)",
        "Emissao":        fmt_date(get_text(ide, "nfe:dhEmi")),
        "Itens":          len(det_list),
        "vNF":            fmt_valor(get_text(total, "nfe:vNF")),
        "vICMS":          fmt_valor(get_text(total, "nfe:vICMS")),
        "vICMSDes":       fmt_valor(get_text(total, "nfe:vICMSDeson")),
        "vIPI":           fmt_valor(get_text(total, "nfe:vIPI")),
        "vPIS":           fmt_valor(get_text(total, "nfe:vPIS")),
        "vCOFINS":        fmt_valor(get_text(total, "nfe:vCOFINS")),
        "Chave NF-e":     chave_resumo,
        "Cod Pais (Dom)": cod_pais_dominio,
        "Aliq PIS Pad":   fmt_decimal(str(aliq_pis_pad), 4),
        "Aliq COF Pad":   fmt_decimal(str(aliq_cof_pad), 4),
        "Grupo":          (f"{grupo_padrao} - {TABELA_GRUPOS.get(grupo_padrao,'GERAL')}"
                           if grupo_padrao > 0 else "Auto (CFOP→SPED Tipo→Grupo)"),
        "Direito Credito": "Sim" if tem_direito_credito else "Nao",
        "Especie":         especie,
        "COFINS Override": "10,25% -> 9,65% (aliq+valor)" if aliq_cof_override is not None else "Nao",
    }
    _conta_map = conta_cfop_map or {"3102":"55","3101":"56","outros":""}
    if incluir_0000:
        lines.append(gerar_registro_0000(cnpj_empresa))
    if incluir_0020 and emit is not None:
        lines.append(gerar_registro_0020(emit, dest=dest_node, is_importacao=importacao))
    if incluir_0100:
        produtos_gerados = set()
        for det in det_list:
            cod = get_text(det.find("nfe:prod", NS), "nfe:cProd")
            if cod not in produtos_gerados:
                r0100 = gerar_registro_0100(det, grupo_padrao=grupo_padrao,
                                             conta_cfop_map=_conta_map)
                if r0100:
                    lines.append(r0100)
                if incluir_0110:
                    lines.append(gerar_registro_0110(
                        det, importacao=importacao,
                        aliq_pis_pad=aliq_pis_pad, aliq_cof_pad=aliq_cof_pad,
                        tem_direito_credito=tem_direito_credito,
                        aliq_cof_override=aliq_cof_override,
                    ))
                produtos_gerados.add(cod)
    lines.append(gerar_registro_1000(nfe, cnpj_empresa, acumulador, especie, importacao,
                                     aliq_cof_override=aliq_cof_override))
    if incluir_1010:
        for r in gerar_registros_1010(nfe):
            lines.append(r)
    if incluir_1015:
        for r in gerar_registros_1015(nfe):
            lines.append(r)
    for r in gerar_registros_1020(nfe, importacao, aliq_cof_override=aliq_cof_override):
        lines.append(r)
    for seq, det in enumerate(det_list, start=1):
        r1030 = gerar_registro_1030(
            det, seq, importacao=importacao,
            aliq_pis_pad=aliq_pis_pad, aliq_cof_pad=aliq_cof_pad,
            tem_direito_credito=tem_direito_credito,
            aliq_cof_override=aliq_cof_override,
        )
        if r1030:
            lines.append(r1030)
    if incluir_1097:
        r1097 = gerar_registro_1097(nfe)
        if r1097:
            lines.append(r1097)
    ibs_gerados = {}
    for det in det_list:
        imp = det.find("nfe:imposto", NS)
        if imp is None: continue
        ibs_node = imp.find("nfe:IBSCBS", NS)
        if ibs_node is None: continue
        ct   = get_text(ibs_node, "nfe:cClassTrib")
        gibs = ibs_node.find("nfe:gIBSCBS", NS)
        if not ct or gibs is None: continue
        if ct not in ibs_gerados:
            ibs_gerados[ct] = {"bc_ibs":0.0,"v_ibs":0.0,"aliq_ibs":"",
                               "bc_cbs":0.0,"v_cbs":0.0,"aliq_cbs":""}
        ibs_gerados[ct]["bc_ibs"] += safe_float(get_text(gibs,"nfe:vBC"))
        guf  = gibs.find("nfe:gIBSUF", NS)
        gmun = gibs.find("nfe:gIBSMun", NS)
        if guf is not None or gmun is not None:
            ibs_gerados[ct]["v_ibs"] += (safe_float(get_text(guf,"nfe:vIBSUF")) +
                                         safe_float(get_text(gmun,"nfe:vIBSMun")))
            ibs_gerados[ct]["aliq_ibs"] = str(round(
                safe_float(get_text(guf,"nfe:pIBSUF")) +
                safe_float(get_text(gmun,"nfe:pIBSMun")), 4))
        gcbs = gibs.find("nfe:gCBS", NS)
        if gcbs is not None:
            ibs_gerados[ct]["bc_cbs"]  += safe_float(get_text(gibs,"nfe:vBC"))
            ibs_gerados[ct]["v_cbs"]   += safe_float(get_text(gcbs,"nfe:vCBS"))
            ibs_gerados[ct]["aliq_cbs"] = get_text(gcbs,"nfe:pCBS")
    for ct, d in ibs_gerados.items():
        lines.append(gerar_registro_1150(
            ct, fmt_valor(str(d["bc_ibs"])),
            fmt_decimal(d["aliq_ibs"]), fmt_valor(str(round(d["v_ibs"], 2)))
        ))
        lines.append(gerar_registro_1151(
            ct, fmt_valor(str(d["bc_cbs"])),
            fmt_decimal(d["aliq_cbs"]), fmt_valor(str(d["v_cbs"]))
        ))
    return "\n".join(lines), resumo, (aliq_pis_pad, aliq_cof_pad)

# ─────────────────────────────────────────────
# SIDEBAR
# ─────────────────────────────────────────────
with st.sidebar:
    st.markdown("### Info")
    st.markdown(f"**Versao:** {VERSAO}")
    st.markdown("**Thomson Reuters | Dominio Sistemas**")
    st.markdown("---")
    st.markdown("### Parametros")
    tem_direito_credito = st.checkbox(
        "Tem direito a credito de PIS/COFINS", value=True,
        help="Marcado: CST de saida convertido para entrada com credito (50). "
             "Desmarcado: CST convertido para entrada sem credito (70-75 / 98).")
    st.markdown("---")
    st.caption("ℹ️ **Especie** detectada automaticamente pelo `<mod>` do XML.")
    st.caption("ℹ️ **CNPJ** extraido automaticamente do XML (`<emit><CNPJ>`).")
    st.caption("ℹ️ **Acumulador** gerenciado pelo DE/PARA de CFOPs abaixo.")
    st.markdown("---")
    st.markdown("### Registros de cadastro")
    inc_0000 = st.checkbox("0000 - Identificacao da empresa", value=True)
    inc_0020 = st.checkbox("0020 - Fornecedor", value=True)
    inc_0100 = st.checkbox("0100 - Produtos", value=True)
    inc_0110 = st.checkbox("0110 - Vigencia PIS/COFINS", value=True)
    st.markdown("---")
    st.markdown("### Registros filhos do 1000")
    inc_1010 = st.checkbox("1010 - Inf. Complementares", value=True)
    inc_1015 = st.checkbox("1015 - Observacoes", value=False)
    inc_1097 = st.checkbox("1097 - Dados do Frete", value=True)
    st.caption("1020 / 1030 / 1150 / 1151 sempre gerados.")
    st.markdown("---")
    st.markdown("### Grupo de Produtos (0100 campo 9)")
    st.caption("Modo `0 = Automatico`: CFOP → SPED Tipo → Grupo Dominio.")
    grupo_selecionado = st.selectbox(
        "Grupo", options=list(TABELA_GRUPOS.keys()),
        format_func=lambda x: f"{x} - {TABELA_GRUPOS[x]}" if x > 0 else TABELA_GRUPOS[x],
        index=0,
    )
    st.markdown("---")
    st.markdown("### Conta Contabil Estoque (0100 campo 70)")
    st.caption("SPED – Conta Contabil estoque – Em seu poder")
    conta_3102   = st.text_input("CFOP 3102 – Mercadoria para Revenda", value="55", max_chars=20)
    conta_3101   = st.text_input("CFOP 3101 – Materia Prima",           value="56", max_chars=20)
    conta_outros = st.text_input("Demais CFOPs",                         value="",  max_chars=20)
    st.markdown("---")
    with st.expander("Tabela de Grupos"):
        for cod, desc in sorted(TABELA_GRUPOS.items()):
            if cod > 0:
                st.caption(f"`{cod:3d}` - {desc}")
    with st.expander("SPED Tipo do item (campo 68) — automatico por CFOP"):
        for cfop_f, tipo in sorted(CFOP_TIPO_SPED.items()):
            grupo_d = TABELA_GRUPOS.get(SPED_TIPO_PARA_GRUPO.get(tipo, 1), "")
            st.caption(f"CFOP `x{cfop_f}` → Tipo `{tipo}` → Grupo `{SPED_TIPO_PARA_GRUPO.get(tipo,1)} - {grupo_d}`")
    with st.expander("Especies automaticas (por mod XML)"):
        for mod, esp in sorted(MOD_PARA_ESPECIE.items()):
            st.caption(f"`mod {mod}` → especie `{esp}`")
    with st.expander("Tabela CST PIS/COFINS Entrada"):
        for cst, desc in sorted(TABELA_CST_PIS_COFINS_ENTRADA.items()):
            st.caption(f"`{cst}` - {desc}")

with st.expander("Instrucoes / Historico de versoes", expanded=False):
    st.markdown("""
        <div class="instrucoes-box">
        <h4>V5.20-FINAL — correcoes de calculo, CST, frete, IBS e triagem</h4>
        <ul>
          <li><b>Triagem</b>: importacao = <code>tpNF 0</code> + CFOP 3xxx, para ZIP e XML avulso.
              Exportacao e demais notas sao ignoradas e listadas na triagem.</li>
          <li><b>COFINS 10,25% → 9,65%</b>: total de COFINS do 1000 e relatorio Excel agora
              acompanham o recalculo. O 1020 codigo 134 mantem o valor pago (XML).</li>
          <li><b>1020 ICMS</b>: outras / IPI / ST rateados por aliquota, sem duplicar quando a nota
              tem mais de uma aliquota.</li>
          <li><b>1020 IPI</b>: isento/NT com base 0,00 e valor em isentas; aliquotas normalizadas.</li>
          <li><b>Modalidade do frete</b> (NF-e 4.0): 0=C, 1=F, 2=T, 3=R, 4=D, 9=S.</li>
          <li><b>CST PIS/COFINS</b>: 99 mantido, 49 → 98; sem direito a credito converte para 70-75 / 98.</li>
          <li><b>IBS</b>: 1030 e 1150 somam <code>gIBSUF</code> + <code>gIBSMun</code>.</li>
        </ul>
        <h4>V5.19-FINAL — sanitizar_texto_livre aplicada em todos os campos de texto livre</h4>
        <ul>
          <li><b>0020</b>: xNome, xFant, xLgr, xCpl, xBairro (emit e dest) sanitizados.</li>
          <li><b>0100</b>: xProd (descricao) e uCom (unidade) sanitizados.</li>
          <li><b>1030</b>: uCom (unidade) sanitizado.</li>
          <li><b>1097</b>: xNome e xEnder do transportador sanitizados.</li>
          <li><b>Excel</b>: xProd na coluna Descricao sanitizado.</li>
          <li>Pipe <code>|</code> em qualquer campo de texto converte para <code>/</code>,
              evitando quebra do leiaute na importacao do Dominio Sistemas.</li>
        </ul>
        <h4>V5.18-FINAL — Tema adaptativo claro/escuro + fmt_valor em todos os campos monetarios</h4>
        <ul>
          <li>CSS com variaveis <code>--tr-*</code> detecta automaticamente o tema do sistema.</li>
          <li>fmt_valor() retorna <b>0,00</b> quando a tag esta ausente ou com valor zero.</li>
        </ul>
        </div>
    """, unsafe_allow_html=True)

# ─────────────────────────────────────────────
# UPLOAD E PROCESSAMENTO
# ─────────────────────────────────────────────
st.markdown("---")
st.markdown("#### Upload de arquivos")
st.caption("Aceita **XML** individuais ou **ZIP**. Somente NF-e de importacao "
           "(**tpNF 0 + CFOP 3xxx**) sao processadas; as demais sao listadas na triagem.")

uploaded_files = st.file_uploader(
    "Selecione arquivos XML ou um arquivo ZIP",
    type=["xml","zip"],
    accept_multiple_files=True,
)

aliq_cof_override = None

if uploaded_files:
    arquivos_para_processar = []
    relatorio_zip           = []
    avulsos = {"zip": "XML(s) avulso(s)", "total": 0, "importacao": 0,
               "ignorados": [], "erros": []}
    for f in uploaded_files:
        nome_lower = f.name.lower()
        if nome_lower.endswith(".zip"):
            zip_bytes = f.read()
            xmls_imp, total_xml, ignorados, erros_parse = extrair_xmls_importacao_do_zip(zip_bytes)
            relatorio_zip.append({
                "zip": f.name, "total": total_xml,
                "importacao": len(xmls_imp), "ignorados": ignorados, "erros": erros_parse
            })
            for item in xmls_imp:
                arquivos_para_processar.append(item)
        elif nome_lower.endswith(".xml"):
            raw = f.read()
            avulsos["total"] += 1
            status, info = classificar_xml(f.name, raw)
            if status == "importacao":
                avulsos["importacao"] += 1
                arquivos_para_processar.append({"nome": f.name, "bytes": sanitizar_xml_bytes(raw)})
            elif status == "ignorado":
                avulsos["ignorados"].append(info)
            else:
                avulsos["erros"].append(info)
    if avulsos["ignorados"] or avulsos["erros"]:
        relatorio_zip.append(avulsos)

    if relatorio_zip:
        st.markdown("#### Relatorio de triagem")
        for rz in relatorio_zip:
            classe = "zip-info" if rz["importacao"] > 0 else "zip-warn"
            st.markdown(
                f'<div class="{classe}"><b>{rz["zip"]}</b> — '
                f'{rz["total"]} XML(s) | <b>{rz["importacao"]} importacao(s)</b> | '
                f'{len(rz["ignorados"])} ignorado(s) | {len(rz["erros"])} erro(s)</div>',
                unsafe_allow_html=True)
            if rz["ignorados"]:
                with st.expander(f"XMLs ignorados ({len(rz['ignorados'])})"):
                    for n in rz["ignorados"]: st.caption(f"  {n}")
            if rz["erros"]:
                with st.expander(f"Erros de parse ({len(rz['erros'])})"):
                    for n in rz["erros"]: st.caption(f"  {n}")

    if not arquivos_para_processar:
        st.warning("Nenhum XML de importacao encontrado para processar.")
        st.stop()

    _tem_cofins_1025 = detectar_cofins_1025_nos_arquivos(arquivos_para_processar)

    if _tem_cofins_1025:
        st.markdown(
            '<div class="cofins-alert">'
            '<b>⚠️ COFINS com aliquota 10,25% detectada nos XMLs carregados.</b><br>'
            '<small>Ative o toggle abaixo para substituir por 9,65% com recalculo do valor '
            '(BC × 9,65% / 100). O PIS nao sera alterado. Apenas itens com COFINS = 10,25% '
            'serao afetados. O 1020 codigo 134 mantem o valor pago no XML.</small>'
            '</div>',
            unsafe_allow_html=True
        )
        override_cofins_ativo = st.toggle(
            "🔄 Substituir COFINS 10,25% → 9,65% (aliquota + recalculo do valor)",
            value=False,
            key="toggle_cofins_override",
        )
        if override_cofins_ativo:
            st.success("✅ Override ativo: COFINS 10,25% → 9,65% com recalculo do valor.")
            aliq_cof_override = 9.65
        else:
            st.caption("ℹ️ Toggle desligado: aliquotas e valores originais do XML serao mantidos.")
            aliq_cof_override = None
        st.markdown("---")

    st.markdown("#### 🔁 DE/PARA: CFOP → Acumulador")
    cfops_detectadas = extrair_cfops_importacao_dos_arquivos(arquivos_para_processar)

    if "cfop_acumulador_map" not in st.session_state:
        st.session_state["cfop_acumulador_map"] = {}
    for cfop in cfops_detectadas:
        if cfop not in st.session_state["cfop_acumulador_map"]:
            st.session_state["cfop_acumulador_map"][cfop] = CFOP_ACUMULADOR_PADRAO.get(cfop, "")

    editar_acumuladores = st.toggle(
        "✏️ Alterar acumuladores padrao", value=False,
        help="Ative para editar o acumulador de cada CFOP detectada nos XMLs."
    )

    if cfops_detectadas:
        cfops_sem_acum = [
            c for c in cfops_detectadas
            if not st.session_state["cfop_acumulador_map"].get(c, "").strip()
        ]
        if editar_acumuladores:
            if cfops_sem_acum:
                st.warning(f"⚠️ {len(cfops_sem_acum)} CFOP(s) sem acumulador: "
                           f"**{', '.join(cfops_sem_acum)}** — preencha antes de processar.")
            else:
                st.success("✅ Todas as CFOPs detectadas possuem acumulador definido.")
            h1, h2, h3, h4 = st.columns([1, 4, 2, 2])
            h1.markdown("**CFOP**"); h2.markdown("**Descricao**")
            h3.markdown("**Acumulador**"); h4.markdown("**Status**")
            st.markdown("<hr style='margin:4px 0 8px 0; border-color:#FF8000;'>", unsafe_allow_html=True)
            novo_mapa = dict(st.session_state["cfop_acumulador_map"])
            for cfop in cfops_detectadas:
                desc   = CFOP_DESCRICAO.get(cfop, "CFOP nao catalogada")
                padrao = CFOP_ACUMULADOR_PADRAO.get(cfop, None)
                atual  = st.session_state["cfop_acumulador_map"].get(cfop, "")
                if not atual.strip():
                    status_txt, status_cor = "⚠️ Nao definido", "#C62828"
                elif padrao is not None and atual == padrao and padrao != "":
                    status_txt, status_cor = "✅ Padrao", "#2E7D32"
                else:
                    status_txt, status_cor = "✏️ Alterado", "#E65100"
                c1, c2, c3, c4 = st.columns([1, 4, 2, 2])
                c1.markdown(f"<span style='font-family:monospace;font-weight:bold;color:#FF8000;'>{cfop}</span>", unsafe_allow_html=True)
                c2.markdown(f"<small style='color:#555;'>{desc}</small>", unsafe_allow_html=True)
                novo_val = c3.text_input(label=f"acum_{cfop}", value=atual, placeholder="Ex: 1157",
                    label_visibility="collapsed", key=f"acum_input_{cfop}", max_chars=10)
                novo_mapa[cfop] = novo_val.strip()
                padrao_label = padrao if (padrao is not None and padrao != "") else "sem padrao"
                c4.markdown(
                    f"<small style='color:{status_cor};font-weight:bold;'>{status_txt}</small>"
                    f"<br><small style='color:#888;'>padrao: {padrao_label}</small>",
                    unsafe_allow_html=True)
            st.session_state["cfop_acumulador_map"] = novo_mapa
            st.markdown("")
            col_reset, _ = st.columns([2, 6])
            with col_reset:
                if st.button("↩️ Restaurar todos os padroes", use_container_width=True):
                    for cfop in cfops_detectadas:
                        st.session_state["cfop_acumulador_map"][cfop] = CFOP_ACUMULADOR_PADRAO.get(cfop, "")
                    st.rerun()
        else:
            if cfops_sem_acum:
                st.warning(f"⚠️ {len(cfops_sem_acum)} CFOP(s) sem acumulador: "
                           f"**{', '.join(cfops_sem_acum)}** — ative '✏️ Alterar' para preencher.")
            h1, h2, h3, h4 = st.columns([1, 4, 2, 2])
            h1.markdown("**CFOP**"); h2.markdown("**Descricao**")
            h3.markdown("**Acumulador**"); h4.markdown("**Status**")
            st.markdown("<hr style='margin:4px 0 8px 0; border-color:#FF8000;'>", unsafe_allow_html=True)
            for cfop in cfops_detectadas:
                desc       = CFOP_DESCRICAO.get(cfop, "CFOP nao catalogada")
                padrao     = CFOP_ACUMULADOR_PADRAO.get(cfop, None)
                acum_atual = st.session_state["cfop_acumulador_map"].get(cfop, "")
                if not acum_atual.strip():
                    status_txt, status_cor = "⚠️ Nao definido", "#C62828"
                    acum_display = "<span style='color:#C62828;'>—</span>"
                elif padrao is not None and acum_atual == padrao and padrao != "":
                    status_txt, status_cor = "✅ Padrao", "#2E7D32"
                    acum_display = f"<b style='font-size:15px;'>{acum_atual}</b>"
                else:
                    status_txt, status_cor = "✏️ Alterado", "#E65100"
                    acum_display = f"<b style='font-size:15px;'>{acum_atual}</b>"
                c1, c2, c3, c4 = st.columns([1, 4, 2, 2])
                c1.markdown(f"<span style='font-family:monospace;font-weight:bold;color:#FF8000;'>{cfop}</span>", unsafe_allow_html=True)
                c2.markdown(f"<small style='color:#555;'>{desc}</small>", unsafe_allow_html=True)
                c3.markdown(acum_display, unsafe_allow_html=True)
                c4.markdown(f"<small style='color:{status_cor};font-weight:bold;'>{status_txt}</small>", unsafe_allow_html=True)
    else:
        st.caption("Nenhuma CFOP de importacao (3xxx) detectada nos arquivos carregados.")

    st.markdown("---")
    mapa_acum = st.session_state.get("cfop_acumulador_map", {})
    cfops_sem_acum_final = [
        c for c in cfops_detectadas
        if not mapa_acum.get(c, "").strip()
    ]
    if cfops_sem_acum_final:
        st.error(
            f"❌ Nao e possivel processar: CFOPs **{', '.join(cfops_sem_acum_final)}** "
            f"sem acumulador. Ative '✏️ Alterar acumuladores padrao' e preencha."
        )
        st.stop()

    conta_cfop_map_atual = {
        "3102": conta_3102.strip(),
        "3101": conta_3101.strip(),
        "outros": conta_outros.strip(),
    }

    all_lines = []; all_resumos = []; all_dados_xls = []; erros = []
    progress = st.progress(0, text="Processando arquivos...")

    for i, arq in enumerate(arquivos_para_processar):
        root_tmp, _ = parse_xml_seguro(arq["bytes"])
        acumulador_nota = "1157"
        especie_nota    = "36"

        if root_tmp is not None:
            nfe_tmp = normalizar_nfe_root(root_tmp)
            try:
                aliq_pis_p, aliq_cof_p = calcular_aliquotas_padrao_nota(nfe_tmp, aliq_cof_override)
                all_dados_xls.extend(
                    extrair_dados_impostos_itens(
                        nfe_tmp, arq["nome"],
                        aliq_pis_p, aliq_cof_p,
                        tem_direito_credito=tem_direito_credito,
                        aliq_cof_override=aliq_cof_override,
                    )
                )
            except Exception:
                pass
            try:
                det_list_tmp = nfe_tmp.findall("nfe:infNFe/nfe:det", NS)
                if det_list_tmp:
                    cfop_primeiro = get_text(
                        det_list_tmp[0].find("nfe:prod", NS), "nfe:CFOP"
                    ).strip()
                    acumulador_nota = resolver_acumulador_por_cfop(
                        cfop_primeiro, mapa_acum, "1157"
                    )
            except Exception:
                pass
            try:
                especie_nota = detectar_especie_por_mod(nfe_tmp)
            except Exception:
                especie_nota = "36"

        texto, resumo, _ = converter_xml(
            arq["bytes"], cnpj_fallback="",
            acumulador=acumulador_nota, especie=especie_nota,
            incluir_0000=inc_0000, incluir_0020=inc_0020,
            incluir_0100=inc_0100, incluir_0110=inc_0110,
            incluir_1010=inc_1010, incluir_1015=inc_1015,
            incluir_1097=inc_1097, grupo_padrao=grupo_selecionado,
            tem_direito_credito=tem_direito_credito,
            conta_cfop_map=conta_cfop_map_atual,
            aliq_cof_override=aliq_cof_override,
        )

        if "erro" in resumo:
            erros.append({"Arquivo": arq["nome"], "Erro": resumo["erro"]})
        else:
            resumo["Acumulador"] = acumulador_nota
            all_lines.append(texto)
            all_resumos.append({"Arquivo": arq["nome"], **resumo})

        progress.progress(
            (i + 1) / len(arquivos_para_processar),
            text=f"Processando {arq['nome']}..."
        )

    progress.empty()

    if erros:
        st.error("Erros encontrados:")
        st.dataframe(erros, use_container_width=True)

    if all_resumos:
        st.success(f"{len(all_resumos)} arquivo(s) convertido(s) com sucesso!")
        cnpjs_unicos = list({r["CNPJ Empresa"]: r for r in all_resumos}.values())
        if cnpjs_unicos:
            st.markdown("#### Empresa / Fornecedor")
            cols = st.columns(min(len(cnpjs_unicos), 4))
            for idx, r in enumerate(cnpjs_unicos[:4]):
                is_imp    = r.get("Importacao","Nao") == "Sim"
                cor       = "#1565C0" if is_imp else "#FF8000"
                pais_info = f" | Pais Dom.: {r.get('Cod Pais (Dom)','')}" if is_imp else ""
                cred_info = "✅ Com credito" if r.get("Direito Credito") == "Sim" else "❌ Sem credito"
                cof_info  = "🔄 COFINS 10,25%→9,65% (aliq+valor)" if r.get("COFINS Override") != "Nao" else ""
                with cols[idx]:
                    st.markdown(
                        f'<div class="cnpj-badge" style="color:{cor};border-color:{cor};">'
                        f'Empresa: {r["CNPJ Empresa"]}</div>'
                        f'<div class="info-origem" style="border-left-color:{cor};">'
                        f'{r.get("Origem CNPJ","")}<br>'
                        f'{"Importacao | Forn: "+r.get("Fornecedor","")[:40]+pais_info if is_imp else "Forn: "+r.get("Fornecedor","")[:50]}'
                        f'<br><small>Aliq. PIS pad: {r.get("Aliq PIS Pad","")} | '
                        f'COFINS pad: {r.get("Aliq COF Pad","")}</small>'
                        f'<br><small>Acumulador: <b>{r.get("Acumulador","")}</b> | {cred_info}</small>'
                        f'<br><small>Emitente NF: <b>{r.get("Emitente NF","")}</b> | '
                        f'Especie: <b>{r.get("Especie","36")}</b></small>'
                        f'{("<br><small style=color:#E65100;><b>"+cof_info+"</b></small>") if cof_info else ""}'
                        f'<br><small>Chave: {r.get("Chave NF-e","")[:22]}...</small>'
                        f'</div>', unsafe_allow_html=True)

        st.markdown("---")
        with st.expander("Resumo das notas processadas", expanded=True):
            st.dataframe(all_resumos, use_container_width=True)

        saida_final = "\n".join(all_lines)
        with st.expander("Preview do arquivo gerado (primeiras 80 linhas)"):
            st.code("\n".join(saida_final.split("\n")[:80]), language="text")

        st.markdown("---")
        saida_ansi = encode_ansi(saida_final)
        col1, col2 = st.columns(2)
        with col1:
            st.download_button(
                label="Baixar Arquivo Dominio (.TXT ANSI)",
                data=saida_ansi, file_name="importacao_dominio.txt",
                mime="text/plain", use_container_width=True, type="primary")
        with col2:
            if EXCEL_DISPONIVEL and all_dados_xls:
                excel_bytes = gerar_excel_relatorio(all_dados_xls)
                st.download_button(
                    label="Baixar Relatorio Excel (.XLSX)",
                    data=excel_bytes, file_name="relatorio_impostos.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    use_container_width=True)
            elif not EXCEL_DISPONIVEL:
                st.warning("openpyxl nao instalado. Execute: pip install openpyxl")

        st.markdown("---")
        st.markdown("#### Estatisticas")
        c1, c2, c3, c4, c5 = st.columns(5)
        c1.metric("Notas",  len(all_resumos))
        c2.metric("Itens",  sum(r.get("Itens",0) for r in all_resumos))
        total_linhas = len([l for l in saida_final.split("\n") if l.startswith("|")])
        c3.metric("Linhas geradas", total_linhas)
        c4.metric("Erros", len(erros))
        try:
            total_nf = sum(
                float(r.get("vNF","0").replace(",","."))
                for r in all_resumos if r.get("vNF")
            )
            c5.metric(
                "Total NF (R$)",
                f"{total_nf:,.2f}".replace(",","X").replace(".",",").replace("X",".")
            )
        except Exception:
            c5.metric("Total NF", "-")
else:
    st.info("Faca o upload de um ou mais arquivos XML ou de um arquivo ZIP contendo XMLs de NF-e.")

st.markdown("---")
st.caption(
    f"Conversor XML NF-e → Dominio Sistemas | Thomson Reuters | Python + Streamlit | {VERSAO}"
)

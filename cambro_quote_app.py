"""
CAMBRO 报价系统 - 简化版（保留配色）
"""

import streamlit as st
import pandas as pd
import pickle
import os
import requests
from io import BytesIO
from datetime import datetime
from openpyxl.styles import Font, Alignment, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.drawing.image import Image as XLImage
import tempfile
from PIL import Image as PILImage

# 路径配置
DATA_DIR = r"c:\Users\Lenovo\Documents\E盘\workbuddy"
INVENTORY_DIR = r"c:\Users\Lenovo\Documents\E盘\workbuddy\库存表"

# 缓存库存表
_inventory_cache = None

def load_inventory():
    """加载最新的库存表"""
    global _inventory_cache
    if _inventory_cache is not None:
        return _inventory_cache
    
    import glob
    try:
        files = glob.glob(os.path.join(INVENTORY_DIR, "*.xls*"))
        if not files:
            print("库存表目录为空")
            return None
        
        # 获取最新的文件
        latest_file = max(files, key=os.path.getmtime)
        print(f"加载库存表: {latest_file}")
        
        # 读取 Excel
        df = pd.read_excel(latest_file)
        # 清理列名
        df.columns = [c.strip() for c in df.columns]
        
        # 只保留需要的列
        item_col = 'Item Number'
        if item_col in df.columns:
            # 提取型号和可用库存
            inv_df = df[[item_col, 'AVAIL']].copy()
            inv_df[item_col] = inv_df[item_col].astype(str).str.strip().str.upper()
            inv_df['AVAIL'] = pd.to_numeric(inv_df['AVAIL'], errors='coerce').fillna(0).astype(int)
            _inventory_cache = inv_df
            print(f"库存表加载成功: {len(inv_df)} 个产品")
            return inv_df
    except Exception as e:
        print(f"加载库存表失败: {e}")
    return None

def check_stock(model_name, qty_needed, inventory_df):
    """
    检查库存状态
    返回: "有库存" 或 "暂缺"
    """
    if inventory_df is None or model_name is None:
        return ""
    
    model_clean = str(model_name).strip().upper()
    match = inventory_df[inventory_df['Item Number'] == model_clean]
    
    if match.empty:
        return "暂缺"  # 未在库存表中找到
    
    avail = match.iloc[0]['AVAIL']
    if pd.isna(avail) or avail <= 0:
        return "暂缺"  # 缺货
    if avail < qty_needed:
        return "暂缺"  # 库存不足
    
    return "有库存"

st.set_page_config(
    page_title="CAMBRO 报价系统",
    page_icon="C",
    layout="wide"
)

# ================================================================
#  多语言支持
# ================================================================

LANGUAGES = {
    "zh": "中文",
    "en": "English",
    "ja": "日本語",
    "de": "Deutsch",
    "fr": "Français",
    "es": "Español"
}

TEXTS = {
    "zh": {
        "title": "CAMBRO 报价系统",
        "settings": "设置",
        "discount": "折扣设置",
        "discount_rate": "折扣率",
        "discounted_price": "折后价",
        "options": "报价选项",
        "add_images": "添加产品图片",
        "add_packing": "添加Packing信息",
        "series": "产品系列",
        "load_capacity": "承重",
        "prefix": "前缀",
        "premium": "Premium",
        "elements_xtra": "Elements XTRA",
        "basics": "Basics",
        "excel_quote": "Excel 报价",
        "model_search": "型号查询",
        "upload_file": "选择 Excel 文件",
        "generate": "生成报价",
        "total": "总产品",
        "matched": "已报价",
        "unmatched": "未匹配",
        "download": "下载报价单",
        "input_model": "输入产品型号",
        "search": "查询",
        "not_found": "未找到",
        "add_to_cart": "添加到报价单",
        "already_added": "已在报价单中",
        "added_success": "已添加",
        "quote_cart": "报价清单",
        "product_count": "产品数",
        "total_price": "总计",
        "quantity": "数量",
        "delete": "删除",
        "clear": "清空报价单",
        "export": "导出报价单",
        "download_excel": "下载 Excel 报价单",
        "no_products": "暂无产品 - 通过上方搜索添加到报价单",
        "example": "例如: CPU182664VC",
        "select_model": "选择产品",
        "clear_matches": "清除结果",
        "cup_rack_calculator": "杯框计算器",
        "cup_diameter": "杯子直径",
        "cup_height": "杯子高度",
        "cup_quantity": "杯子数量",
        "glass_material": "玻璃杯",
        "plastic_cup": "塑料杯",
        "recommend_cup_rack": "推荐杯框",
        "rack_model": "推荐型号",
        "compartments": "分格数量",
        "rack_height": "杯框高度",
        "racks_needed": "需要杯框数量",
        "total_capacity": "总容量",
        "extenders": "扩展架数量",
        "query_price": "查询此型号价格",
        "example": "例如: CPU182664VC",
        "cup_rack_desc": "根据杯子尺寸自动推荐合适的Camrack型号和数量",
        "help_diameter": "测量玻璃杯的最大直径",
        "help_height": "测量从杯底到杯口的高度",
        "help_quantity": "需要存放的杯子总数",
        "rack_result_desc": "每个杯框可存放 {compartments} 个杯子，需要 {racks_needed} 个杯框才能存放全部 {quantity} 个杯子，杯框高度 {height}cm（含 {extenders} 个扩展架）",
        "cup_size_error": "杯子尺寸超出Camrack适用范围，请考虑其他存储方案",
        "no_inventory": "未找到库存表",
        "img_load_failed": "图片加载失败",
        "rack_reference_table": "Camrack 型号参考表",
        "rack_compartments": "分格数",
        "rack_size_mm": "尺寸 (mm)",
        "rack_diameter_range": "适用直径"
    },
    "en": {
        "title": "CAMBRO Quote System",
        "settings": "Settings",
        "discount": "Discount",
        "discount_rate": "Discount Rate",
        "discounted_price": "Discounted Price",
        "options": "Options",
        "add_images": "Add Product Images",
        "add_packing": "Add Packing Info",
        "series": "Product Series",
        "load_capacity": "Load Capacity",
        "prefix": "Prefix",
        "premium": "Premium",
        "elements_xtra": "Elements XTRA",
        "basics": "Basics",
        "excel_quote": "Excel Quote",
        "model_search": "Model Search",
        "upload_file": "Select Excel File",
        "generate": "Generate Quote",
        "total": "Total",
        "matched": "Matched",
        "unmatched": "Unmatched",
        "download": "Download Quote",
        "download_excel": "Download Excel",
        "input_model": "Enter Model Number",
        "search": "Search",
        "not_found": "Not Found",
        "add_to_cart": "Add to Quote",
        "already_added": "Already in Quote",
        "added_success": "Added",
        "quote_cart": "Quote List",
        "product_count": "Products",
        "total_price": "Total",
        "quantity": "Qty",
        "delete": "Delete",
        "clear": "Clear",
        "export": "Export Quote",
        "no_products": "No products - Search above to add",
        "example": "e.g.: CPU182664VC",
        "select_model": "Select Product",
        "clear_matches": "Clear Results",
        "cup_rack_calculator": "Cup Rack Calculator",
        "cup_diameter": "Cup Diameter",
        "cup_height": "Cup Height",
        "cup_quantity": "Cup Quantity",
        "glass_material": "Glass Cup",
        "plastic_cup": "Plastic Cup",
        "recommend_cup_rack": "Recommend Cup Rack",
        "rack_model": "Recommended Model",
        "compartments": "Compartments",
        "rack_height": "Rack Height",
        "racks_needed": "Racks Needed",
        "total_capacity": "Total Capacity",
        "extenders": "Extenders",
        "query_price": "Query Price",
        "example": "e.g.: CPU182664VC",
        "cup_rack_desc": "Automatically recommend suitable Camrack model and quantity based on cup dimensions",
        "help_diameter": "Measure the maximum diameter of the glass",
        "help_height": "Measure from bottom to top of the cup",
        "help_quantity": "Total number of cups to store",
        "rack_result_desc": "Each rack holds {compartments} cups, you need {racks_needed} racks for all {quantity} cups, rack height {height}cm (with {extenders} extenders)",
        "cup_size_error": "Cup size exceeds Camrack适用范围 please consider other storage solutions",
        "no_inventory": "Inventory file not found",
        "img_load_failed": "Image load failed",
        "rack_reference_table": "Camrack Model Reference",
        "rack_compartments": "Compartments",
        "rack_size_mm": "Size (mm)",
        "rack_diameter_range": "Diameter Range"
    },
    "ja": {
        "title": "CAMBRO 見積システム",
        "settings": "設定",
        "discount": "割引",
        "discount_rate": "割引率",
        "discounted_price": "割引価格",
        "options": "オプション",
        "add_images": "商品画像を追加",
        "add_packing": "梱包情報を追加",
        "series": "製品シリーズ",
        "load_capacity": "耐負荷",
        "prefix": "プレフィックス",
        "premium": "Premium",
        "elements_xtra": "Elements XTRA",
        "basics": "Basics",
        "excel_quote": "Excel見積",
        "model_search": "型番検索",
        "upload_file": "Excelファイルを選択",
        "generate": "見積作成",
        "total": "合計",
        "matched": "マッチ",
        "unmatched": "不一致",
        "download": "見積をダウンロード",
        "input_model": "型番を入力",
        "search": "検索",
        "not_found": "見つかりません",
        "add_to_cart": "見積に追加",
        "already_added": "見積に存在します",
        "added_success": "追加しました",
        "quote_cart": "見積リスト",
        "product_count": "製品数",
        "total_price": "合計",
        "quantity": "数量",
        "delete": "削除",
        "clear": "クリア",
        "export": "エクスポート",
        "download_excel": "Excelをダウンロード",
        "no_products": "製品がありません - 上で検索して追加",
        "example": "例: CPU182664VC",
        "select_model": "製品を選択",
        "clear_matches": "結果をクリア",
        "cup_rack_calculator": "カップラック計算機",
        "cup_diameter": "カップ直径",
        "cup_height": "カップ高さ",
        "cup_quantity": "カップ数量",
        "glass_material": "ガラスカップ",
        "plastic_cup": "プラスチックカップ",
        "recommend_cup_rack": "カップラック推奨",
        "rack_model": "推奨モデル",
        "compartments": "区画数",
        "rack_height": "ラック高さ",
        "racks_needed": "必要ラック数",
        "total_capacity": "総容量",
        "extenders": "エクステンダー数",
        "query_price": "価格を検索",
        "example": "例: CPU182664VC",
        "cup_rack_desc": "カップサイズに基づいて適切なCamrackモデルを自動推薦",
        "help_diameter": "ガラスの最大径を測定",
        "help_height": "底部から上部までの高さを測定",
        "help_quantity": "保管するカップの合計数",
        "rack_result_desc": "各ラックは {compartments} 個のカップを保持でき全部で {quantity} 個のために {racks_needed} 個のリACKが必要、ラック高さ {height}cm（{extenders} 個のエクステンダー付き）",
        "cup_size_error": "カップサイズがCamrackの適用範囲を超えています。他の保管方法を検討してください",
        "no_inventory": "在庫表が見つかりません",
        "img_load_failed": "画像の読み込みに失敗しました",
        "rack_reference_table": "Camrack モデル一覧",
        "rack_compartments": "区画数",
        "rack_size_mm": "サイズ (mm)",
        "rack_diameter_range": "適用径"
    },
    "de": {
        "title": "CAMBRO Angebotssystem",
        "settings": "Einstellungen",
        "discount": "Rabatt",
        "discount_rate": "Rabattsatz",
        "discounted_price": "Rabattierter Preis",
        "options": "Optionen",
        "add_images": "Produktbilder hinzufugen",
        "add_packing": "Verpackungsinfo hinzufugen",
        "series": "Produktserie",
        "load_capacity": "Tragfahigkeit",
        "prefix": "Prafix",
        "premium": "Premium",
        "elements_xtra": "Elements XTRA",
        "basics": "Basics",
        "excel_quote": "Excel Angebot",
        "model_search": "Modellsuche",
        "upload_file": "Excel-Datei auswahlen",
        "generate": "Angebot erstellen",
        "total": "Gesamt",
        "matched": "Gematcht",
        "unmatched": "Nicht gefunden",
        "download": "Angebot herunterladen",
        "input_model": "Modellnummer eingeben",
        "search": "Suchen",
        "not_found": "Nicht gefunden",
        "add_to_cart": "Zum Angebot hinzufugen",
        "already_added": "Bereits im Angebot",
        "added_success": "Hinzugefugt",
        "quote_cart": "Angebotsliste",
        "product_count": "Produkte",
        "total_price": "Gesamt",
        "quantity": "Menge",
        "delete": "Loschen",
        "clear": "Leeren",
        "export": "Exportieren",
        "download_excel": "Excel herunterladen",
        "no_products": "Keine Produkte - Suchen Sie oben um hinzuzufugen",
        "example": "z.B.: CPU182664VC",
        "select_model": "Produkt auswahlen",
        "clear_matches": "Ergebnisse loschen",
        "cup_rack_calculator": "Becherregal-Rechner",
        "cup_diameter": "Becherdurchmesser",
        "cup_height": "Becherhohe",
        "cup_quantity": "Becheranzahl",
        "glass_material": "Glasbecher",
        "plastic_cup": "Plastikbecher",
        "recommend_cup_rack": "Becherregal empfehlen",
        "rack_model": "Empfohlenes Modell",
        "compartments": "Facher",
        "rack_height": "Regalhohe",
        "racks_needed": "Benotigte Regale",
        "total_capacity": "Gesamtkapazitat",
        "extenders": "Verlangerungen",
        "query_price": "Preis abfragen",
        "example": "z.B.: CPU182664VC",
        "cup_rack_desc": "Automatisch passendes Camrack-Modell basierend auf Tassenabmessungen empfehlen",
        "help_diameter": "Maximalen Durchmesser des Glases messen",
        "help_height": "Vom Boden bis zur Oberseite der Tasse messen",
        "help_quantity": "Gesamtzahl der zu lagernden Tassen",
        "rack_result_desc": "Jedes Rack fasst {compartments} Tassen, Sie benotigen {racks_needed} Racks fur alle {quantity} Tassen, Rackhohe {height}cm (mit {extenders} Verlangerungen)",
        "cup_size_error": "Tassengrosse uberschreitet Camrack-Anwendungsbereich, bitte andere Losungen in Betracht ziehen",
        "no_inventory": "Bestandsdatei nicht gefunden",
        "img_load_failed": "Bild konnte nicht geladen werden",
        "rack_reference_table": "Camrack Modellreferenz",
        "rack_compartments": "Facher",
        "rack_size_mm": "Grosse (mm)",
        "rack_diameter_range": "Durchmesserbereich"
    },
    "fr": {
        "title": "CAMBRO Systeme de Devis",
        "settings": "Parametres",
        "discount": "Remise",
        "discount_rate": "Taux de remise",
        "discounted_price": "Prix remisé",
        "options": "Options",
        "add_images": "Ajouter images produit",
        "add_packing": "Ajouter info emballage",
        "series": "Serie de produits",
        "load_capacity": "Capacite de charge",
        "prefix": "Prefixe",
        "premium": "Premium",
        "elements_xtra": "Elements XTRA",
        "basics": "Basics",
        "excel_quote": "Devis Excel",
        "model_search": "Recherche modele",
        "upload_file": "Selectionner fichier Excel",
        "generate": "Generer devis",
        "total": "Total",
        "matched": "Correspondu",
        "unmatched": "Non trouve",
        "download": "Telecharger devis",
        "input_model": "Entrer numero modele",
        "search": "Rechercher",
        "not_found": "Non trouve",
        "add_to_cart": "Ajouter au devis",
        "already_added": "Deja dans le devis",
        "added_success": "Ajoute",
        "quote_cart": "Liste de devis",
        "product_count": "Produits",
        "total_price": "Total",
        "quantity": "Qte",
        "delete": "Supprimer",
        "clear": "Vider",
        "export": "Exporter",
        "download_excel": "Telecharger Excel",
        "no_products": "Aucun produit - Rechercher pour ajouter",
        "exemple": "ex: CPU182664VC",
        "select_model": "Selectionner produit",
        "clear_matches": "Effacer resultats",
        "cup_rack_calculator": "Calculateur de rack",
        "cup_diameter": "Diametre tasse",
        "cup_height": "Hauteur tasse",
        "cup_quantity": "Quantite tasses",
        "glass_material": "Tasse en verre",
        "plastic_cup": "Tasse plastique",
        "recommend_cup_rack": "Recommander rack",
        "rack_model": "Modele recommande",
        "compartments": "Compartiments",
        "rack_height": "Hauteur rack",
        "racks_needed": "Racks necessaires",
        "total_capacity": "Capacite totale",
        "extenders": "Extendeurs",
        "query_price": "Verifier prix",
        "example": "ex: CPU182664VC",
        "cup_rack_desc": "Recommander automatiquement le modele Camrack adapte selon les dimensions de la tasse",
        "help_diameter": "Mesurer le diametre maximum du verre",
        "help_height": "Mesurer du fond au sommet de la tasse",
        "help_quantity": "Nombre total de tasses a ranger",
        "rack_result_desc": "Chaque rack contient {compartments} tasses, vous avez besoin de {racks_needed} racks pour toutes les {quantity} tasses, hauteur du rack {height}cm (avec {extenders} extensions)",
        "cup_size_error": "La taille de la tasse depasse la plage d'application de Camrack, envisagez d'autres solutions de stockage",
        "no_inventory": "Fichier d'inventaire non trouve",
        "img_load_failed": "Echec du chargement de l'image",
        "rack_reference_table": "Reference Modeles Camrack",
        "rack_compartments": "Compartiments",
        "rack_size_mm": "Taille (mm)",
        "rack_diameter_range": "Plage Diametre"
    },
    "es": {
        "title": "CAMBRO Sistema de Cotizacion",
        "settings": "Configuracion",
        "discount": "Descuento",
        "discount_rate": "Tasa de descuento",
        "discounted_price": "Precio con descuento",
        "options": "Opciones",
        "add_images": "Agregar imagenes",
        "add_packing": "Agregar info/empaque",
        "series": "Serie de productos",
        "load_capacity": "Capacidad",
        "prefix": "Prefijo",
        "premium": "Premium",
        "elements_xtra": "Elements XTRA",
        "basics": "Basics",
        "excel_quote": "Cotizacion Excel",
        "model_search": "Buscar modelo",
        "upload_file": "Seleccionar archivo Excel",
        "generate": "Generar cotizacion",
        "total": "Total",
        "matched": "Coincide",
        "unmatched": "No coincide",
        "download": "Descargar cotizacion",
        "input_model": "Ingrese modelo",
        "search": "Buscar",
        "not_found": "No encontrado",
        "add_to_cart": "Agregar a cotizacion",
        "already_added": "Ya en cotizacion",
        "added_success": "Agregado",
        "quote_cart": "Lista de cotizacion",
        "product_count": "Productos",
        "total_price": "Total",
        "quantity": "Cant",
        "delete": "Eliminar",
        "clear": "Limpiar",
        "export": "Exportar",
        "download_excel": "Descargar Excel",
        "no_products": "Sin productos - Busque arriba",
        "example": "ej: CPU182664VC",
        "select_model": "Seleccionar producto",
        "clear_matches": "Borrar resultados",
        "cup_rack_calculator": "Calculadora de rack",
        "cup_diameter": "Diametro vaso",
        "cup_height": "Altura vaso",
        "cup_quantity": "Cantidad vasos",
        "glass_material": "Vaso de vidrio",
        "plastic_cup": "Vaso plastico",
        "recommend_cup_rack": "Recomendar rack",
        "rack_model": "Modelo recomendado",
        "compartments": "Compartimentos",
        "rack_height": "Altura rack",
        "racks_needed": "Racks necesarios",
        "total_capacity": "Capacidad total",
        "extenders": "Extensores",
        "query_price": "Consultar precio",
        "example": "ej: CPU182664VC",
        "cup_rack_desc": "Recomendar automaticamente el modelo Camrack adecuado segun las dimensiones del vaso",
        "help_diameter": "Medir el diametro maximo del vaso",
        "help_height": "Medir desde el fondo hasta la parte superior del vaso",
        "help_quantity": "Numero total de vasos a almacenar",
        "rack_result_desc": "Cada rack contiene {compartments} vasos, necesitas {racks_needed} racks para todos los {quantity} vasos, altura del rack {height}cm (con {extenders} extensores)",
        "cup_size_error": "El tamano del vaso excede el rango de aplicacion de Camrack, considere otras soluciones de almacenamiento",
        "no_inventory": "Archivo de inventario no encontrado",
        "img_load_failed": "Error al cargar la imagen",
        "rack_reference_table": "Referencia de Modelos Camrack",
        "rack_compartments": "Compartimentos",
        "rack_size_mm": "Tamano (mm)",
        "rack_diameter_range": "Rango Diametro"
    }
}

def t(key):
    lang = st.session_state.get("lang", "zh")
    return TEXTS.get(lang, TEXTS["zh"]).get(key, key)

# ================================================================
#  配色 CSS
# ================================================================

st.markdown("""
<style>
    /* 配色方案 */
    :root {
        --primary: #005696;
        --primary-hover: #004a7c;
        --success: #30d158;
        --warning: #ff3b30;
        --bg-light: #f5f5f7;
        --text-main: #1d1d1f;
        --text-sub: #86868b;
    }
    
    /* 侧边栏样式 */
    [data-testid="stSidebar"] {
        background: linear-gradient(180deg, #f8fafc 0%, #eef2f6 100%) !important;
        padding: 16px !important;
    }
    
    [data-testid="stSidebar"] .header {
        font-size: 18px;
        font-weight: 600;
        color: #1d1d1f;
        padding: 12px 0 8px 0;
        border-bottom: 2px solid #005696;
        margin-bottom: 16px;
    }
    
    [data-testid="stSidebar"] .section {
        background: #ffffff;
        border-radius: 12px;
        padding: 16px;
        margin-bottom: 16px;
        box-shadow: 0 1px 3px rgba(0,0,0,0.08);
        border: 1px solid #e8e8ed;
    }
    
    [data-testid="stSidebar"] .section-title {
        font-size: 14px;
        font-weight: 600;
        color: #005696;
        margin-bottom: 12px;
        display: flex;
        align-items: center;
        gap: 8px;
    }
    
    [data-testid="stSidebar"] .section-title::before {
        content: "";
        width: 4px;
        height: 16px;
        background: #005696;
        border-radius: 2px;
    }
    
    [data-testid="stSidebar"] .stNumberInput > div > div > div[data-baseweb="input"] {
        background: #f8fafc;
        border: 1px solid #e2e8f0;
        border-radius: 8px;
    }
    
    [data-testid="stSidebar"] .stCheckbox > label > div:first-child {
        background: #f8fafc;
        border-radius: 6px;
        padding: 8px 12px;
        border: 1px solid #e2e8f0;
    }
    
    [data-testid="stSidebar"] table th {
        background: #005696 !important;
        color: #ffffff !important;
        font-weight: 500 !important;
        padding: 8px !important;
    }
    
    [data-testid="stSidebar"] table td {
        padding: 6px 8px !important;
        border-bottom: 1px solid #e8e8ed;
    }
    
    /* 表格样式 */
    .dataframe thead th {
        background: #005696 !important;
        color: #ffffff !important;
        font-weight: 600 !important;
        font-size: 13px !important;
        border: none !important;
        padding: 12px !important;
    }
    
    .dataframe tbody tr:nth-child(even) {
        background: #f9f9f9;
    }
    
    /* 隐藏默认元素 */
    #MainMenu {visibility: hidden;}
    footer {visibility: hidden;}
</style>
""", unsafe_allow_html=True)


# ================================================================
#  数据加载
# ================================================================

@st.cache_data
def load_data():
    data = {}
    for key, filename in [
        ('prices', 'cambro_list_price.pkl'),
        ('images', 'cambro_images.pkl'),
        ('packing', 'cambro_packing.pkl')
    ]:
        path = os.path.join(DATA_DIR, filename)
        if os.path.exists(path):
            with open(path, 'rb') as f:
                data[key] = pickle.load(f)
    return data


def find_match(df, model_clean, match_col='Item Number'):
    if df is None or df.empty or not model_clean:
        return None
    match = df[df[match_col].str.strip() == model_clean]
    if match.empty:
        match = df[df[match_col].str.startswith(model_clean, na=False)]
    if match.empty:
        match = df[df[match_col].str.contains(model_clean, case=False, na=False)]
    return match.iloc[0] if not match.empty else None


def detect_language(text):
    """检测文本语言类型，返回语言代码: en, ja, de, fr, es, zh"""
    if text is None or not isinstance(text, str):
        return 'zh'
    
    import re
    # 统计字符类型
    chinese = len(re.findall(r'[\u4e00-\u9fff]', text))
    japanese = len(re.findall(r'[\u3040-\u309f\u30a0-\u30ff]', text))
    german = len(re.findall(r'[\u00c0-\u00ff]', text))  # 包含德语特殊字符
    # 简单统计拉丁字母占比
    latin = len(re.findall(r'[a-zA-Z]', text))
    total = len(text)
    
    if total == 0:
        return 'zh'
    
    # 计算非中文占比
    non_chinese = total - chinese
    if non_chinese / total > 0.7:
        if japanese > 0:
            return 'ja'
        elif german > 0 or 'ö' in text.lower() or 'ä' in text.lower() or 'ü' in text.lower():
            return 'de'
        elif 'é' in text.lower() or 'è' in text.lower() or 'à' in text.lower():
            return 'fr'
        elif 'ñ' in text.lower() or 'ó' in text.lower() or 'í' in text.lower():
            return 'es'
        else:
            return 'en'
    return 'zh'


# 描述字段多语言映射
DESC_FIELDS = {
    'en': 'English Description',
    'zh': 'Item Description',
    'ja': 'Item Description',  # 日语也用英文描述
    'de': 'English Description',
    'fr': 'English Description',
    'es': 'English Description'
}


def search_price(model, prices_df, discount=0.43):
    if prices_df is None or prices_df.empty:
        return None, None, None
    model_clean = str(model).strip().replace('*', '')
    row = find_match(prices_df, model_clean)
    if row is None:
        return None, None, None
    list_price = row.get('Item List Price: RMB', 0)
    if pd.isna(list_price) or list_price == 0:
        return None, None, None
    return list_price, round(list_price * discount, 2), row.get('Item Description', '')


def detect_model_col(df):
    for col in df.columns:
        if '参考品牌规格' in str(col) or '规格' in str(col):
            return col
    for col in df.columns:
        if '型号' in str(col).upper() or 'MODEL' in str(col).upper():
            return col
    return df.columns[0]


def detect_qty_col(df):
    for col in df.columns:
        if '数量' in str(col) or 'QTY' in str(col).upper() or 'QUANTITY' in str(col).upper():
            return col
    return None


def process_excel_file(uploaded_file, discount, data, add_images=False, add_packing=False, inventory_df=None):
    try:
        if hasattr(uploaded_file, 'read'):
            df = pd.read_excel(uploaded_file)
        else:
            df = pd.read_excel(BytesIO(uploaded_file))
        
        # 检测Excel语言 - 统计所有文本列的外语占比
        all_text = ' '.join([str(v) for v in df.values.flatten() if pd.notna(v) and isinstance(v, str)])
        detected_lang = detect_language(all_text)
        
        # 根据语言选择描述字段
        desc_col = DESC_FIELDS.get(detected_lang, 'Item Description')
        
        model_col = detect_model_col(df)
        qty_col = detect_qty_col(df)

        if '品牌' not in df.columns:
            df['品牌'] = 'CAMBRO'
        df['List Price'] = None
        df['折后单价'] = None
        df['折后总价'] = None
        df['状态'] = None
        df['库存'] = ''  # 新增库存列
        df['产品描述'] = None  # 添加描述列

        prices_df = data.get('prices')
        images_df = data.get('images')
        packing_df = data.get('packing')

        for idx, row in df.iterrows():
            model = str(row[model_col]).strip() if pd.notna(row[model_col]) else ''
            if not model:
                df.at[idx, '状态'] = '空型号'
                continue

            model_clean = model.replace('*', '').strip()
            match = find_match(prices_df, model_clean)
            
            # 获取数量用于库存检查
            qty = 1
            if qty_col and pd.notna(row.get(qty_col)):
                try:
                    qty = int(float(str(row[qty_col]).strip()))
                except (ValueError, TypeError):
                    qty = 1

            if match is not None:
                list_price = match.get('Item List Price: RMB', 0)
                if pd.notna(list_price) and list_price > 0:
                    discounted_price = round(list_price * discount, 2)
                    
                    df.at[idx, 'List Price'] = list_price
                    df.at[idx, '折后单价'] = discounted_price
                    df.at[idx, '折后总价'] = round(discounted_price * qty, 2)
                    df.at[idx, '状态'] = '有价'
                    
                    # 检查库存
                    df.at[idx, '库存'] = check_stock(model_clean, qty, inventory_df)
                    
                    # 添加产品描述（根据检测到的语言选择）
                    desc_value = match.get(desc_col, match.get('Item Description', ''))
                    if pd.notna(desc_value):
                        df.at[idx, '产品描述'] = desc_value
                    
                    # 添加图片URL
                    if add_images and images_df is not None:
                        img_match = find_match(images_df, model_clean)
                        if img_match is not None:
                            img_url = img_match.get('Image Url 1', '')
                            if pd.notna(img_url) and img_url:
                                df.at[idx, '图片URL'] = img_url
                    
                    # 添加Packing信息
                    if add_packing and packing_df is not None:
                        pack_match = find_match(packing_df, model_clean)
                        if pack_match is not None:
                            for col in ['Carton Quantity', 'Carton Height', 'Carton Length', 'Carton Width', 'Cube', 'Shipping Weight']:
                                if col in pack_match.index:
                                    df.at[idx, col] = pack_match[col]
                else:
                    df.at[idx, '状态'] = 'NO PRICE'
            else:
                df.at[idx, '状态'] = '非CAMBRO产品不报价'

        # 返回DataFrame和检测到的语言
        return df, detected_lang

    except Exception as e:
        st.error(f"处理文件时出错: {str(e)}")
        return None


# ================================================================
#  主程序
# ================================================================

def main():
    if 'quote_cart' not in st.session_state:
        st.session_state.quote_cart = []
    if 'last_search' not in st.session_state:
        st.session_state.last_search = None
    if 'added_success' not in st.session_state:
        st.session_state.added_success = None
    
    st.title(t("title"))
    
    # 加载数据
    data = load_data()
    prices_df = data.get('prices')
    images_df = data.get('images')
    packing_df = data.get('packing')
    
    # 加载库存表
    inventory_df = load_inventory()
    
    # 侧边栏
    with st.sidebar:
        # 语言选择
        st.markdown('<div class="header">' + t("settings") + '</div>', unsafe_allow_html=True)
        lang_idx = list(LANGUAGES).index(st.session_state.get("lang", "zh"))
        selected_lang = st.selectbox("Language / 语言", list(LANGUAGES.keys()), 
                                     index=lang_idx, 
                                     format_func=lambda x: LANGUAGES[x])
        if selected_lang != st.session_state.get("lang", "zh"):
            st.session_state.lang = selected_lang
            st.rerun()
        
        st.markdown('<div class="section"><div class="section-title">' + t("discount") + '</div>', unsafe_allow_html=True)
        discount = st.number_input(t("discount_rate"), min_value=0.01, max_value=1.0, value=0.43, step=0.01, format="%.2f")
        st.write(f"{t('discounted_price')} =面价 x **{discount:.2f}**")
        st.markdown('</div>', unsafe_allow_html=True)
        
        # 库存表状态
        st.markdown('<div class="section"><div class="section-title">库存表</div>', unsafe_allow_html=True)
        if inventory_df is not None:
            st.success(f"已加载: {len(inventory_df)} 个产品")
        else:
            st.warning(t("no_inventory") if t("no_inventory") != "no_inventory" else "未找到库存表")
            st.caption("请在 库存表 文件夹中放置 Excel 文件")
        
        # 刷新库存按钮
        if st.button("🔄 刷新库存"):
            global _inventory_cache
            _inventory_cache = None
            st.rerun()
        st.markdown('</div>', unsafe_allow_html=True)
        
        st.markdown('<div class="section"><div class="section-title">' + t("options") + '</div>', unsafe_allow_html=True)
        add_images = st.checkbox(t("add_images"), value=False)
        add_packing = st.checkbox(t("add_packing"), value=False)
        st.markdown('</div>', unsafe_allow_html=True)
        
        st.markdown('<div class="section"><div class="section-title">' + t("series") + '</div>', unsafe_allow_html=True)
        st.markdown(f"""
        | {t('premium')} | {t('load_capacity')} | {t('prefix')} |
        |:---:|:---:|:---:|
        | {t('premium')} | 910kg | CPU |
        | {t('elements_xtra')} | 1090kg | EXU |
        | {t('basics')} | 800kg | CBU |
        """)
        st.markdown('</div>', unsafe_allow_html=True)
    
    # Tabs
    tab1, tab2, tab3 = st.tabs([t("excel_quote"), t("model_search"), t("cup_rack_calculator")])
    
    # -------- Tab 1: Excel 上传 --------
    with tab1:
        uploaded_file = st.file_uploader("选择 Excel 文件", type=['xlsx', 'xls'])
        
        if uploaded_file:
            if st.button(t("generate"), type="primary"):
                with st.spinner("处理中..."):
                    # 调试信息
                    if add_images:
                        st.info(f"已选择添加图片，数据中共有 {len(images_df)} 个产品有图片")
                    result = process_excel_file(uploaded_file, discount, data, add_images, add_packing, inventory_df)
                
                if result is not None:
                    result_df, detected_lang = result
                    
                    # 显示检测到的语言
                    lang_names = {'zh': '中文', 'en': 'English', 'ja': '日本語', 'de': 'Deutsch', 'fr': 'Français', 'es': 'Español'}
                    st.info(f"检测到客户语言: {lang_names.get(detected_lang, detected_lang)} - 将使用对应的产品描述")
                    
                    # 根据语言调整输出列名
                    output_cols = {
                        'zh': {'状态': 'Status', '库存': 'Stock', 'List Price': 'List Price', '折后单价': 'Discounted Price', '折后总价': 'Total'},
                        'en': {'状态': 'Status', '库存': 'Stock', 'List Price': 'List Price', '折后单价': 'Discounted Price', '折后总价': 'Total'},
                        'ja': {'状态': 'Status', '库存': 'Stock', 'List Price': 'List Price', '折后单价': 'Discounted Price', '折后总价': 'Total'},
                        'de': {'状态': 'Status', '库存': 'Stock', 'List Price': 'List Price', '折后单价': 'Discounted Price', '折后总价': 'Total'},
                        'fr': {'状态': 'Status', '库存': 'Stock', 'List Price': 'List Price', '折后单价': 'Discounted Price', '折后总价': 'Total'},
                        'es': {'状态': 'Status', '库存': 'Stock', 'List Price': 'List Price', '折后单价': 'Discounted Price', '折后总价': 'Total'}
                    }
                    
                    col_mapping = output_cols.get(detected_lang, output_cols['en'])
                    
                    # 检查是否有图片URL列
                    if '图片URL' in result_df.columns:
                        img_count = result_df['图片URL'].notna().sum()
                        st.success(f"成功添加 {img_count} 个产品图片")
                    
                    total = len(result_df)
                    matched = len(result_df[result_df['状态'] == '有价'])
                    no_match = len(result_df[result_df['状态'] == '非CAMBRO产品不报价'])
                    
                    c1, c2, c3 = st.columns(3)
                    c1.metric(t("total"), total)
                    c2.metric(t("matched"), matched)
                    c3.metric(t("unmatched"), no_match)
                    
                    for col in ['List Price', '折后单价', '折后总价']:
                        if col in result_df.columns:
                            result_df[col] = result_df[col].apply(
                                lambda x: f'¥{round(x, 2):.2f}' if pd.notna(x) else x
                            )
                    
                    # 预览显示颜色（根据状态格式化）
                    def color_row(row):
                        if row['状态'] == '有价':
                            return ['background-color: #ffffe6e6; color: #1d1d1f'] * len(row)  # 浅黄色-匹配
                        elif row['状态'] == '非CAMBRO产品不报价':
                            return ['background-color: #ffcccc; color: #1d1d1f'] * len(row)  # 浅红色-不匹配
                        return ['background-color: #ffffff; color: #1d1d1f'] * len(row)
                    
                    st.dataframe(result_df.style.apply(color_row, axis=1), use_container_width=True)
                    
                    # 导出 Excel（带颜色标记）
                    output = BytesIO()
                    with pd.ExcelWriter(output, engine='openpyxl') as writer:
                        result_df.to_excel(writer, index=False, sheet_name='报价单')
                        wb = writer.book
                        ws = wb.active
                        
                        # 找到状态列
                        status_col = None
                        for i, col in enumerate(result_df.columns, 1):
                            if col == '状态':
                                status_col = i
                                break
                        
                        if status_col:
                            # 浅黄色(匹配) = FFE6E6E6 (AARRGGBB格式)
                            # 浅红色(不匹配) = FFFFCCCC (AARRGGBB格式)
                            light_yellow_fill = PatternFill(start_color='FFE6E6E6', end_color='FFE6E6E6', fill_type='solid')
                            light_red_fill = PatternFill(start_color='FFFFCCCC', end_color='FFFFCCCC', fill_type='solid')
                            
                            for r in range(2, len(result_df) + 2):  # 从第2行开始（表头后）
                                status = ws.cell(r, status_col).value
                                fill = None
                                if status == '有价':
                                    fill = light_yellow_fill  # 匹配=浅黄色
                                elif status == '非CAMBRO产品不报价':
                                    fill = light_red_fill   # 不匹配=浅红色
                                
                                if fill:
                                    for c in range(1, len(result_df.columns) + 1):
                                        ws.cell(r, c).fill = fill
                            
                            # 嵌入图片缩略图
                            img_col = None
                            for i, col in enumerate(result_df.columns, 1):
                                if col == '图片URL':
                                    img_col = i
                                    break
                            
                            if img_col:
                                # 设置图片列宽
                                ws.column_dimensions[get_column_letter(img_col)].width = 15
                                
                                st.info("正在下载图片，请稍候...")
                                
                                img_count = 0
                                for r in range(2, len(result_df) + 2):
                                    img_url = ws.cell(r, img_col).value
                                    if img_url and str(img_url).startswith('http'):
                                        try:
                                            # 下载图片
                                            resp = requests.get(img_url, timeout=10)
                                            if resp.status_code == 200:
                                                # 打开图片并压缩 - 使用PILImage而不是Image
                                                img = PILImage.open(BytesIO(resp.content))
                                                # 设置缩略图尺寸
                                                img.thumbnail((100, 75))  # 宽100px，高75px
                                                
                                                # 保存到临时文件
                                                tmp = tempfile.NamedTemporaryFile(suffix='.png', delete=False)
                                                img.save(tmp.name)
                                                
                                                # 嵌入Excel
                                                excel_img = XLImage(tmp.name)
                                                # 设置图片在Excel中的显示尺寸（单位：像素）
                                                excel_img.width = 100
                                                excel_img.height = 75
                                                ws.add_image(excel_img, f'{get_column_letter(img_col)}{r}')
                                                
                                                # 调整行高以适配图片（单位：点，1像素≈0.75点）
                                                ws.row_dimensions[r].height = 60
                                                
                                                # 清除URL文字
                                                ws.cell(r, img_col).value = ""
                                                tmp.close()
                                                img_count += 1
                                        except Exception as e:
                                            ws.cell(r, img_col).value = t("img_load_failed")
                                
                                st.success(f"成功添加 {img_count} 个产品图片")
                    
                    # 设置列宽 - 根据列数和类型动态设置
                    default_widths = {
                        'A': 8, 'B': 18, 'C': 45, 'D': 12, 'E': 12, 
                        'F': 8, 'G': 14, 'H': 15, 'I': 12, 'J': 12, 'K': 10, 'L': 15
                    }
                    for i, col in enumerate(result_df.columns, 1):
                        col_letter = get_column_letter(i)
                        if col_letter in default_widths:
                            ws.column_dimensions[col_letter].width = default_widths[col_letter]
                    
                    st.download_button(
                        label=t("download"),
                        data=output.getvalue(),
                        file_name=f"CAMBRO报价单_{datetime.now().strftime('%Y%m%d')}.xlsx",
                        type="primary"
                    )
    
    # -------- Tab 2: 型号查询 --------
    with tab2:
        col1, col2 = st.columns([3, 1])
        with col1:
            model_input = st.text_input(t("input_model"), placeholder=t("example"))
        with col2:
            st.write("")
            search_btn = st.button(t("search"), type="primary")
        
        # 模糊匹配搜索
        if search_btn and model_input:
            with st.spinner(t("search") + "..."):
                # 模糊搜索
                if prices_df is not None:
                    fuzzy_results = prices_df[prices_df['Item Number'].str.contains(model_input.upper(), case=False, na=False)]
                    
                    if len(fuzzy_results) > 0 and len(fuzzy_results) <= 20:
                        # 显示匹配列表让客户选择
                        st.session_state.fuzzy_matches = fuzzy_results
                    elif len(fuzzy_results) > 20:
                        st.session_state.fuzzy_matches = fuzzy_results.head(20)
                        st.warning(f"找到 {len(fuzzy_results)} 个结果，显示前20个")
                    else:
                        # 精确匹配
                        list_price, discounted_price, desc = search_price(model_input, prices_df, discount)
                        if list_price:
                            st.session_state.last_search = {
                                'model': model_input,
                                'desc': desc,
                                'list_price': list_price,
                                'discounted_price': discounted_price
                            }
        
        # 显示模糊匹配结果
        if st.session_state.get('fuzzy_matches') is not None:
            matches = st.session_state.fuzzy_matches
            st.markdown("#### " + t("matched") + f" ({len(matches)})")
            
            # 显示选项供选择
            options = []
            for _, row in matches.iterrows():
                model = row.get('Item Number', '')
                desc = row.get('Item Description', '')[:50]
                price = row.get('Item List Price: RMB', 0)
                options.append(f"{model} - {desc}... ¥{price:,.0f}")
            
            selected = st.selectbox(t("select_model"), options if options else [""], 
                               format_func=lambda x: x)
            
            col_btn1, col_btn2 = st.columns([1, 1])
            with col_btn1:
                if st.button(t("add_to_cart"), type="primary", key="add_to_cart_exact"):
                    if selected:
                        model = selected.split(" - ")[0]
                        row = matches[matches['Item Number'] == model].iloc[0]
                        list_price = row.get('Item List Price: RMB', 0)
                        discounted_price = round(list_price * discount, 2)
                        desc = row.get('Item Description', '')
                        
                        if model not in [item['model'] for item in st.session_state.quote_cart]:
                            st.session_state.quote_cart.append({
                                'model': model,
                                'desc': desc,
                                'list_price': list_price,
                                'discounted_price': discounted_price,
                                'quantity': 1
                            })
                            st.session_state.added_success = model
                        else:
                            st.warning(model + " " + t("already_added"))
            
            with col_btn2:
                if st.button(t("clear_matches")):
                    st.session_state.fuzzy_matches = None
                    st.rerun()
        
        # 原有的精确查找结果
        if st.session_state.get('last_search'):
            result = st.session_state.last_search
            st.success(f"型号: {result['model']} | 描述: {result['desc']}")
            st.write(f"面价: ¥{result['list_price']:,.2f} | 折后价: ¥{result['discounted_price']:,.2f}")
            
            if st.button(t("add_to_cart"), type="primary", key="add_to_cart_list"):
                existing = [i for i, item in enumerate(st.session_state.quote_cart) 
                            if item['model'] == result['model']]
                if existing:
                    st.warning(f"{result['model']} " + t("already_added"))
                else:
                    st.session_state.quote_cart.append({
                        'model': result['model'],
                        'desc': result['desc'],
                        'list_price': result['list_price'],
                        'discounted_price': result['discounted_price'],
                        'quantity': 1
                    })
                    st.session_state.added_success = result['model']
        
        if st.session_state.get('added_success'):
            st.success(f"已添加 {st.session_state.added_success} 到报价单")
        
        # 报价清单
        st.divider()
        st.subheader(t("quote_cart"))
        
        if st.session_state.quote_cart:
            if st.session_state.get('added_success'):
                del st.session_state.added_success
            
            cart_df = pd.DataFrame(st.session_state.quote_cart)
            total_items = len(cart_df)
            total_price = (cart_df['discounted_price'] * cart_df['quantity']).sum()
            
            m1, m2 = st.columns(2)
            m1.metric(t("product_count"), total_items)
            m2.metric(t("total_price"), f"¥{total_price:,.2f}")
            
            for i, item in enumerate(st.session_state.quote_cart):
                qty_key = f"qty_{item['model']}"
                if qty_key not in st.session_state:
                    st.session_state[qty_key] = item['quantity']
                
                cols = st.columns([1, 2, 2, 1, 1])
                with cols[0]:
                    st.write(f"{i+1}.")
                with cols[1]:
                    st.write(item['model'])
                with cols[2]:
                    st.caption(item['desc'][:30] + "...")
                with cols[3]:
                    qty = st.number_input(t("quantity"), min_value=1, key=qty_key, label_visibility="collapsed")
                # 同步数量到quote_cart
                st.session_state.quote_cart[i]['quantity'] = qty
                with cols[4]:
                    if st.button(t("delete"), key=f"del_{item['model']}"):
                        st.session_state.quote_cart = [x for x in st.session_state.quote_cart 
                                                      if x['model'] != item['model']]
                        if qty_key in st.session_state:
                            del st.session_state[qty_key]
            
            if st.button(t("clear")):
                st.session_state.quote_cart = []
            
            if st.button(t("export"), type="primary"):
                export_df = pd.DataFrame([{
                    '序号': i + 1,
                    '产品型号': item['model'],
                    '产品描述': item['desc'],
                    '面价': item['list_price'],
                    '折后单价': item['discounted_price'],
                    '数量': item['quantity'],
                    '折后总价': item['discounted_price'] * item['quantity']
                } for i, item in enumerate(st.session_state.quote_cart)])
                
                total_row = pd.DataFrame([{
                    '序号': '',
                    '产品型号': '',
                    '产品描述': '总计',
                    '面价': '',
                    '折后单价': '',
                    '数量': sum(item['quantity'] for item in st.session_state.quote_cart),
                    '折后总价': sum(item['discounted_price'] * item['quantity'] 
                                  for item in st.session_state.quote_cart)
                }])
                
                export_df = pd.concat([export_df, total_row], ignore_index=True)
                
                output = BytesIO()
                with pd.ExcelWriter(output, engine='openpyxl') as writer:
                    export_df.to_excel(writer, index=False, sheet_name='报价单')
                    wb = writer.book
                    ws = wb.active
                    
                    # 设置表头样式
                    header_fill = PatternFill(start_color='FF005696', end_color='FF005696', fill_type='solid')
                    header_font = Font(color='FFFFFFFF', bold=True, size=11)
                    for cell in ws[1]:
                        cell.fill = header_fill
                        cell.font = header_font
                        cell.alignment = Alignment(horizontal='center', vertical='center')
                    
                    # 设置列宽
                    ws.column_dimensions['A'].width = 8
                    ws.column_dimensions['B'].width = 18
                    ws.column_dimensions['C'].width = 45
                    ws.column_dimensions['D'].width = 12
                    ws.column_dimensions['E'].width = 12
                    ws.column_dimensions['F'].width = 8
                    ws.column_dimensions['G'].width = 14
                
                st.download_button(
                    label="下载 Excel 报价单",
                    data=output.getvalue(),
                    file_name=f"CAMBRO自定义报价单_{datetime.now().strftime('%Y%m%d')}.xlsx",
                    mime="application/vnd.ms-excel",
                    type="primary"
                )
        else:
            st.info(t("no_products"))
    
    # -------- Tab 3: 杯框计算器 --------
    with tab3:
        st.subheader(t("cup_rack_calculator"))
        st.markdown(t("cup_rack_desc") if t("cup_rack_desc") != "cup_rack_desc" else "根据杯子尺寸自动推荐合适的Camrack型号和数量")
        
        # 杯框选择规则
        def recommend_cup_rack(diameter_mm, height_mm, quantity):
            """
            根据杯子直径和高度推荐杯框
            返回：{'model': '9S318', 'compartments': 9, 'racks_needed': 2}
            """
            # 1. 根据直径确定分格数量
            if diameter_mm <= 80:
                compartments = 36
                base_model = '36S318'
            elif diameter_mm <= 100:
                compartments = 25
                base_model = '25S318'
            elif diameter_mm <= 120:
                compartments = 16
                base_model = '16S318'
            elif diameter_mm <= 150:
                compartments = 9
                base_model = '9S318'
            else:
                return None  # 杯子太大
            
            # 2. 根据高度确定扩展架数量
            # Camrack标准高度：base=18cm, 每个extender=6cm
            height_cm = height_mm / 10
            if height_cm <= 18:
                extenders = 0
                rack_height = 18
            elif height_cm <= 24:
                extenders = 1
                rack_height = 24
            elif height_cm <= 30:
                extenders = 2
                rack_height = 30
            elif height_cm <= 36:
                extenders = 3
                rack_height = 36
            else:
                return None  # 杯子太高
            
            # 3. 计算需要的杯框数量
            racks_needed = (quantity + compartments - 1) // compartments
            
            # 4. 构造完整型号
            if extenders == 0:
                model = base_model
            else:
                model = f"{base_model.split('S')[0]}S{base_model.split('S')[1]}+{extenders}E"
            
            return {
                'model': model,
                'compartments': compartments,
                'rack_height_cm': rack_height,
                'extenders': extenders,
                'racks_needed': racks_needed,
                'total_capacity': compartments * racks_needed
            }
        
        # UI输入
        col1, col2, col3 = st.columns(3)
        
        with col1:
            diameter = st.number_input(
                t("cup_diameter") + " (mm)",
                min_value=0,
                max_value=200,
                value=80,
                step=5,
                help=t("help_diameter")
            )
        
        with col2:
            height = st.number_input(
                t("cup_height") + " (mm)",
                min_value=0,
                max_value=400,
                value=180,
                step=10,
                help=t("help_height")
            )
        
        with col3:
            quantity = st.number_input(
                t("cup_quantity"),
                min_value=1,
                value=36,
                step=1,
                help=t("help_quantity")
            )
        
        # 推荐按钮
        if st.button(t("recommend_cup_rack"), type="primary", use_container_width=True):
            result = recommend_cup_rack(diameter, height, quantity)
            
            if result is None:
                st.error(t("cup_size_error"))
            else:
                # 将推荐结果保存到session_state（页面rerun后仍能访问）
                st.session_state.cup_rack_result = result
                # 显示推荐结果
                st.success("### " + t("recommend_cup_rack"))
                
                res_col1, res_col2 = st.columns(2)
                
                with res_col1:
                    st.metric(t("rack_model"), result['model'])
                    st.metric(t("compartments"), f"{result['compartments']} 格")
                    st.metric(t("rack_height"), f"{result['rack_height_cm']} cm")
                
                with res_col2:
                    st.metric(t("racks_needed"), f"{result['racks_needed']} 个")
                    st.metric(t("total_capacity"), f"{result['total_capacity']} 个杯子")
                    st.metric(t("extenders"), f"{result['extenders']} 个")
                
                # 显示说明
                st.info(f"""
                **说明：**
                - 每个杯框可存放 {result['compartments']} 个杯子
                - 需要 {result['racks_needed']} 个杯框才能存放全部 {quantity} 个杯子
                - 杯框高度 {result['rack_height_cm']}cm（含 {result['extenders']} 个扩展架）
                """)
        
        # 显示已保存的推荐结果（如果有）
        if st.session_state.get('cup_rack_result') is not None:
            result = st.session_state.cup_rack_result
            
            # 查询按钮（添加到报价车）
            if st.button(t("query_price"), key="query_cup_rack"):
                model_to_search = result['model']
                # 使用search_price函数查询（支持前缀匹配）
                list_price, discounted_price, desc = search_price(model_to_search, prices_df, discount)
                if list_price:
                    st.session_state.last_search = {
                        'model': model_to_search,
                        'desc': desc,
                        'list_price': list_price,
                        'discounted_price': discounted_price
                    }
                else:
                    # 尝试直接搜索第一个匹配的型号
                    match = find_match(prices_df, model_to_search)
                    if match is not None:
                        st.session_state.last_search = {
                            'model': match['Item Number'],
                            'desc': match.get('Description', ''),
                            'list_price': match.get('Item List Price: RMB', 0),
                            'discounted_price': match.get('Item List Price: RMB', 0) * (1 - discount)
                        }
                st.rerun()
        
        # 显示所有Camrack型号参考表
        with st.expander(t("rack_reference_table") if t("rack_reference_table") != "rack_reference_table" else "Camrack 型号参考表"):
            reference_data = {
                t("rack_compartments"): [9, 9, 9, 16, 16, 16, 25, 25, 25, 36, 36, 36],
                t("rack_model"): ['9S318', '9S434', '9S638', '16S318', '16S434', '16S638',
                       '25S318', '25S434', '25S638', '36S318', '36S434', '36S638'],
                t("rack_size_mm"): ['500x500x143', '500x500x184', '500x500x225',
                              '500x500x143', '500x500x184', '500x500x225',
                              '500x500x143', '500x500x184', '500x500x225',
                              '500x500x143', '500x500x184', '500x500x225'],
                t("rack_diameter_range"): ['≤150mm', '≤150mm', '≤150mm', '≤120mm', '≤120mm', '≤120mm',
                             '≤100mm', '≤100mm', '≤100mm', '≤80mm', '≤80mm', '≤80mm']
            }
            ref_df = pd.DataFrame(reference_data)
            st.dataframe(ref_df, use_container_width=True, hide_index=True)


if __name__ == "__main__":
    main()
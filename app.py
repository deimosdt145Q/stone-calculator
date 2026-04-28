import streamlit as st
import pandas as pd
import io
import base64
import matplotlib.pyplot as plt
import numpy as np
import openpyxl
import rectpack
from itertools import product as iter_product
import os
import json

# Константы
CUTTER_GAP = 10
UE_RATE = 90.0

CUTOUT_PRICES_UE = {
    "Вырез под мойку": 115,
    "Вырез под мойку подстольный монтаж": 195,
    "Вырез под варочную панель до 600 мм": 99,
    "Вырез под смеситель, дозатор, клапан автомат.": 16,
    "Вырез под розетку": 16
}
SERVICE_MOUNTING_PER_SQM_UE = 108
SERVICE_JOINT_PRICE_UE = 78
SERVICE_UNDERMOUNT_SINK_UE = 75
SERVICE_DROPIN_SINK_UE = 25

PLINTH_CATEGORIES = [
    {"name": "20-30 мм", "min_h": 20, "max_h": 30, "price_per_m_ue": 42},
    {"name": "40-50 мм", "min_h": 40, "max_h": 50, "price_per_m_ue": 49},
    {"name": "60-70 мм", "min_h": 60, "max_h": 70, "price_per_m_ue": 56},
]
PLINTH_MOUNTING_PER_M_UE = 40

EDGE_TYPES = {
    "А1/А2": (50, None),
    "А3/А4/А5/А6": (82, None),
    "В1/В2": (107, 40),
    "В10/В12": (176, 60)
}

MEASUREMENT_PRICE_RUB = 5000
DELIVERY_PRICE_RUB = 7500

BRANDS = ["Vicostone", "Avarus", "Caesarstone", "Radianz"]
BRAND_CURRENCY = {
    "Vicostone": "USD",
    "Avarus": "USD",
    "Caesarstone": "EUR",
    "Radianz": "USD"
}

DESIGN_FULL_UE = 200
DESIGN_HALF_UE = 100

DATA_DIR = "brand_data"
CONFIG_FILE = os.path.join(DATA_DIR, "config.json")

# Создаём папку для данных, если её нет
os.makedirs(DATA_DIR, exist_ok=True)

class Product:
    def __init__(self, width, height, quantity=1, product_type="countertop"):
        self.width = width
        self.height = height
        self.quantity = quantity
        self.product_type = product_type
        self.cutouts = []
        self.plinth_category = None

    def add_cutout(self, cutout_type, count):
        if self.product_type == "plinth":
            return
        for i, (t, c) in enumerate(self.cutouts):
            if t == cutout_type:
                self.cutouts[i] = (t, c + count)
                return
        self.cutouts.append((cutout_type, count))

    def get_total_cutouts_count(self):
        return sum(c for _, c in self.cutouts)

    def get_area_sqm(self):
        return (self.width * self.height) / 1_000_000

    def get_display_name(self):
        if self.product_type == "countertop":
            return "Столешница"
        elif self.product_type == "panel":
            return "Стеновая панель"
        else:
            if self.plinth_category:
                return f"Плинтус {self.plinth_category['name']}"
            return "Плинтус"

    def set_plinth_category(self):
        h = self.height
        if h < 20 or h > 80:
            return False
        if h < 35:
            self.plinth_category = PLINTH_CATEGORIES[0]
        elif h <= 50:
            self.plinth_category = PLINTH_CATEGORIES[1]
        else:
            self.plinth_category = PLINTH_CATEGORIES[2]
        return True

def load_price_data_from_bytes(file_bytes):
    wb = openpyxl.load_workbook(io.BytesIO(file_bytes), data_only=True)
    sheet = wb.active
    data = []
    normal_w, normal_h = 3000, 1400
    jumbo_w, jumbo_h = 3290, 1640
    try:
        header_row = next(sheet.iter_rows(min_row=2, max_row=2, values_only=True))
        if header_row[3]:
            parts = str(header_row[3]).lower().replace('normal','').strip()
            if 'x' in parts:
                dims = parts.split('x')
                if len(dims) == 2:
                    normal_w = int(''.join(filter(str.isdigit, dims[0])))
                    normal_h = int(''.join(filter(str.isdigit, dims[1])))
        if header_row[4]:
            parts = str(header_row[4]).lower().replace('jumbo','').strip()
            if 'x' in parts:
                dims = parts.split('x')
                if len(dims) == 2:
                    jumbo_w = int(''.join(filter(str.isdigit, dims[0])))
                    jumbo_h = int(''.join(filter(str.isdigit, dims[1])))
    except:
        pass

    for row in sheet.iter_rows(min_row=3, values_only=True):
        if not row[0]:
            continue
        article = row[0]
        name = row[1]
        try:
            price_normal = float(row[3]) if row[3] is not None else None
        except (ValueError, TypeError):
            price_normal = None
        try:
            price_jumbo = float(row[4]) if row[4] is not None else None
        except (ValueError, TypeError):
            price_jumbo = None
        data.append({
            'article': article,
            'name': name,
            'price_normal': price_normal,
            'price_jumbo': price_jumbo
        })
    return data, (normal_w, normal_h, jumbo_w, jumbo_h)

def pack_on_sheets(rects, bin_sizes):
    packer = rectpack.newPacker(rotation=True)
    for bw, bh in bin_sizes:
        packer.add_bin(bw, bh)
    for i, (w, h, part) in enumerate(rects):
        packer.add_rect(w, h, rid=i)
    packer.pack()
    all_sheets = []
    for abin in packer:
        if abin.used_area() == 0:
            continue
        bw, bh = abin.width, abin.height
        sheet_rects = []
        for rect in abin:
            part = rects[rect.rid][2]
            sheet_rects.append({
                'x': rect.x, 'y': rect.y,
                'w': rect.width, 'h': rect.height,
                'part': part
            })
        all_sheets.append(((bw, bh), sheet_rects))
    placed = sum(len(s[1]) for s in all_sheets)
    return placed == len(rects), all_sheets

def plot_packing(sheet, sheet_w, sheet_h, all_products):
    fig, ax = plt.subplots()
    colors = plt.cm.tab20(np.linspace(0, 1, len(all_products)+1))
    half_gap = CUTTER_GAP / 2.0
    for rect_data in sheet:
        x = rect_data['x'] + half_gap
        y = rect_data['y'] + half_gap
        w = rect_data['w'] - CUTTER_GAP
        h = rect_data['h'] - CUTTER_GAP
        part = rect_data['part']
        if hasattr(part, 'product_type') and part.product_type == "edge":
            display_name = "Кромка"
            color = 'gray'
        else:
            try:
                idx = all_products.index(part)
            except ValueError:
                idx = 0
            color = colors[idx % len(colors)]
            display_name = f"{part.get_display_name()}\n{part.width}x{part.height}"
        ax.add_patch(plt.Rectangle((x, y), w, h, linewidth=1, edgecolor='black', facecolor=color, alpha=0.6))
        ax.text(x + w/2, y + h/2, display_name, ha='center', va='center', fontsize=8, wrap=True)
    ax.set_xlim(0, sheet_w)
    ax.set_ylim(0, sheet_h)
    ax.set_aspect('equal')
    ax.set_title(f"Лист (размер {sheet_w}x{sheet_h} мм)")
    ax.invert_yaxis()
    return fig

# ------------------ Инициализация session_state и загрузка сохранённых данных ------------------
if 'initialized' not in st.session_state:
    st.session_state.products = []
    st.session_state.brand_data_dict = {b: [] for b in BRANDS}
    st.session_state.brand_files_dict = {b: None for b in BRANDS}
    st.session_state.brand_dims_dict = {b: (3000, 1400, 3290, 1640) for b in BRANDS}
    st.session_state.file_to_brand = {}

    # Загружаем config.json с путями к сохранённым файлам
    if os.path.exists(CONFIG_FILE):
        with open(CONFIG_FILE, 'r', encoding='utf-8') as f:
            saved_paths = json.load(f)
            for brand, path in saved_paths.items():
                if brand in BRANDS and os.path.exists(path):
                    with open(path, 'rb') as ef:
                        try:
                            price_data, dims = load_price_data_from_bytes(ef.read())
                            st.session_state.brand_data_dict[brand] = price_data
                            st.session_state.brand_files_dict[brand] = os.path.basename(path)
                            st.session_state.brand_dims_dict[brand] = dims
                            st.session_state.file_to_brand[os.path.basename(path)] = brand
                        except Exception:
                            pass
    st.session_state.initialized = True

# ------------------ Streamlit интерфейс ------------------
st.set_page_config(page_title="Расчёт столешниц", layout="wide")
st.title("Расчёт столешниц из кварцевого агломерата")

# Боковая панель
with st.sidebar:
    st.header("Материал")
    brand = st.selectbox("Бренд", BRANDS)
    currency = BRAND_CURRENCY[brand]

    # Текущий файл для выбранного бренда
    current_file = st.session_state.brand_files_dict.get(brand)
    if current_file:
        st.info(f"Загружен файл: {current_file}")

    uploaded_file = st.file_uploader(
        "Загрузите прайс-лист (Excel)",
        type="xlsx",
        help="Выберите файл Excel. Один файл может быть привязан только к одному бренду."
    )

    if uploaded_file is not None:
        fname = uploaded_file.name
        existing_brand = st.session_state.file_to_brand.get(fname)
        if existing_brand and existing_brand != brand:
            st.warning(f"Файл {fname} уже привязан к бренду **{existing_brand}**. Пожалуйста, выберите другой файл.")
        else:
            # Сохраняем файл локально
            safe_name = f"brand_{brand}.xlsx"
            save_path = os.path.join(DATA_DIR, safe_name)
            with open(save_path, 'wb') as f:
                f.write(uploaded_file.read())
            # Загружаем данные
            with open(save_path, 'rb') as f:
                price_data, dims = load_price_data_from_bytes(f.read())
            st.session_state.brand_data_dict[brand] = price_data
            st.session_state.brand_files_dict[brand] = fname
            st.session_state.brand_dims_dict[brand] = dims
            st.session_state.file_to_brand[fname] = brand

            # Обновляем config.json
            saved_paths = {}
            if os.path.exists(CONFIG_FILE):
                with open(CONFIG_FILE, 'r') as cf:
                    saved_paths = json.load(cf)
            saved_paths[brand] = save_path
            with open(CONFIG_FILE, 'w') as cf:
                json.dump(saved_paths, cf, indent=4)

            st.success(f"Загружено {len(price_data)} позиций из {fname}")

    # Берём данные текущего бренда
    price_data = st.session_state.brand_data_dict[brand]
    normal_w, normal_h, jumbo_w, jumbo_h = st.session_state.brand_dims_dict[brand]

    if price_data:
        article_options = [f"{d['article']} - {d['name']}" for d in price_data]
        selected_article = st.selectbox("Артикул", article_options)
        article_code = selected_article.split(' - ')[0]
        article_info = next((d for d in price_data if d['article'] == article_code), None)
    else:
        selected_article = st.selectbox("Артикул", [])
        article_info = None

    col1, col2 = st.columns(2)
    usd_cb = col1.number_input("Курс $", value=90.0, step=0.01, format="%.2f")
    eur_cb = col2.number_input("Курс €", value=100.0, step=0.01, format="%.2f")

    st.header("Кромка")
    edge_type = st.selectbox("Тип кромки", list(EDGE_TYPES.keys()))
    if edge_type.startswith("А"):
        total_edge_mm = st.number_input("Общая длина (мм)", 0, 100000, 0)
    else:
        strip_len = st.number_input("Длина отрезка (мм)", 10, 5000, 300, 10)
        if st.button("Добавить отрезок"):
            if 'edge_strips' not in st.session_state:
                st.session_state.edge_strips = []
            st.session_state.edge_strips.append(strip_len)
            st.success(f"Добавлен отрезок {strip_len} мм")
        if 'edge_strips' in st.session_state and st.session_state.edge_strips:
            st.write("Добавленные отрезки:")
            for i, length in enumerate(st.session_state.edge_strips):
                col_a, col_b = st.columns([3, 1])
                col_a.write(f"{i+1}. {length:.0f} мм")
                if col_b.button("Удалить", key=f"del_edge_{i}"):
                    st.session_state.edge_strips.pop(i)
                    st.rerun()

    st.header("Сервис")
    joints_countertop = st.number_input("Соед. столешниц", 0, 100, 0)
    joints_panel = st.number_input("Соед. панелей", 0, 100, 0)
    undermount = st.number_input("Подстольная мойка", 0, 100, 0)
    dropin = st.number_input("Накладная мойка", 0, 100, 0)
    measurement = st.number_input("Замер (МКАД)", 0, 10, 0)
    delivery = st.number_input("Доставка (МКАД)", 0, 10, 0)
    disc_material = st.number_input("Скидка на материал %", 0.0, 100.0, 0.0, 1.0)
    disc_labor = st.number_input("Скидка на работы %", 0.0, 100.0, 0.0, 1.0)

# Основная область: добавление изделий
st.subheader("Изделия")
with st.expander("Добавить новое изделие"):
    col_type, col_w, col_h, col_q = st.columns([2,1,1,1])
    ptype = col_type.selectbox("Тип", ["Столешница", "Стеновая панель", "Плинтус"])
    if ptype == "Столешница":
        l1, l2 = "Глубина (мм)", "Длина (мм)"
    elif ptype == "Стеновая панель":
        l1, l2 = "Высота (мм)", "Длина (мм)"
    else:
        l1, l2 = "Длина (мм)", "Высота (мм)"
    w_val = col_w.number_input(l1, 10, 5000, 600, 10)
    h_val = col_h.number_input(l2, 10, 5000, 1200, 10)
    qty = col_q.number_input("Кол-во", 1, 100, 1)
    if st.button("Добавить"):
        if ptype == "Столешница":
            actual_type = "countertop"
        elif ptype == "Стеновая панель":
            actual_type = "panel"
        else:
            actual_type = "plinth"
        prod = Product(w_val, h_val, qty, actual_type)
        if actual_type == "plinth":
            if not prod.set_plinth_category():
                st.error("Высота плинтуса должна быть 20–80 мм")
                st.stop()
        st.session_state.products.append(prod)
        st.rerun()

# Таблица текущих изделий
if st.session_state.products:
    df = pd.DataFrame([
        {
            "Тип": p.get_display_name(),
            "Ширина": p.width,
            "Высота": p.height,
            "Кол-во": p.quantity,
            "Вырезы": p.get_total_cutouts_count()
        } for p in st.session_state.products
    ])
    st.dataframe(df, use_container_width=True)

    if st.button("Удалить последнее изделие"):
        st.session_state.products.pop()
        st.rerun()

    st.subheader("Добавить вырез к изделию")
    if st.session_state.products:
        product_labels = [
            f"{i+1}. {p.get_display_name()} ({p.width}x{p.height}, {p.quantity} шт.)"
            for i, p in enumerate(st.session_state.products)
        ]
        selected_label = st.selectbox("Выберите изделие", product_labels)
        selected_index = product_labels.index(selected_label)
        target = st.session_state.products[selected_index]

        if target.product_type != "plinth":
            cut_type = st.selectbox(
                "Тип выреза",
                list(CUTOUT_PRICES_UE.keys()) if target.product_type == "countertop" else ["Вырез под розетку"]
            )
            cut_qty = st.number_input("Количество", 1, 50, 1)
            if st.button("Добавить вырез"):
                target.add_cutout(cut_type, cut_qty)
                st.success(f"Вырез '{cut_type}' x{cut_qty} добавлен к {target.get_display_name()}")
        else:
            st.info("На плинтус вырезы не добавляются")
    else:
        st.info("Добавьте изделия, чтобы добавить к ним вырезы.")

# Кнопка Расчёт
if st.button("Рассчитать"):
    if not st.session_state.products:
        st.error("Добавьте хотя бы одно изделие")
    elif not article_info:
        st.error("Загрузите прайс-лист и выберите артикул")
    else:
        with st.spinner("Раскрой..."):
            products = st.session_state.products

            edge_strips = []
            if edge_type.startswith("В") and 'edge_strips' in st.session_state:
                edge_strips = st.session_state.edge_strips.copy()
            elif edge_type.startswith("А"):
                total_edge_mm_val = total_edge_mm

            cb_rate = usd_cb if currency == "USD" else eur_cb
            def material_price(price):
                return price * cb_rate * 1.05

            available_bins = []
            if article_info['price_normal'] is not None:
                mp = material_price(article_info['price_normal'])
                full = mp + DESIGN_FULL_UE * UE_RATE
                half = (mp / 2.0) + DESIGN_HALF_UE * UE_RATE
                available_bins.append(("Normal", (normal_w, normal_h), full))
                available_bins.append(("Normal half", (normal_w, normal_h // 2), half))
            if article_info['price_jumbo'] is not None:
                mp = material_price(article_info['price_jumbo'])
                full = mp + DESIGN_FULL_UE * UE_RATE
                half = (mp / 2.0) + DESIGN_HALF_UE * UE_RATE
                available_bins.append(("Jumbo", (jumbo_w, jumbo_h), full))
                available_bins.append(("Jumbo half", (jumbo_w, jumbo_h // 2), half))

            if not available_bins:
                st.error("Нет доступных листов")
                st.stop()

            rects = []
            for p in products:
                w = p.width + CUTTER_GAP
                h = p.height + CUTTER_GAP
                for _ in range(p.quantity):
                    rects.append((w, h, p))

            total_edge_length_m = 0.0
            if edge_type.startswith("В"):
                _, strip_h = EDGE_TYPES[edge_type]
                for length_mm in edge_strips:
                    sw = length_mm + CUTTER_GAP
                    sh = strip_h + CUTTER_GAP
                    class EdgePart:
                        pass
                    ep = EdgePart()
                    ep.width, ep.height = length_mm, strip_h
                    ep.product_type = "edge"
                    rects.append((sw, sh, ep))
                    total_edge_length_m += length_mm / 1000.0
            else:
                total_edge_length_m = total_edge_mm_val / 1000.0

            bin_types = [b[0] for b in available_bins]
            bin_sizes = [b[1] for b in available_bins]
            bin_prices = [b[2] for b in available_bins]
            best_cost = float('inf')
            best_sheets = None
            best_desc = ""
            for counts in iter_product(*[range(0, 6) for _ in bin_types]):
                if sum(counts) == 0: continue
                bins = []
                for i, cnt in enumerate(counts):
                    bins.extend([bin_sizes[i]] * cnt)
                ok, sheets = pack_on_sheets(rects, bins)
                if ok:
                    cst = sum(counts[i] * bin_prices[i] for i in range(len(bin_types)))
                    if cst < best_cost:
                        best_cost = cst
                        best_sheets = sheets
                        best_desc = ", ".join([f"{counts[i]}×{bin_types[i]}" for i in range(len(bin_types)) if counts[i] > 0])

            if not best_sheets:
                st.error("Не удалось упаковать")
                st.stop()

            mat_full = best_cost
            mat_disc = mat_full * (disc_material / 100.0)
            mat_cost = mat_full - mat_disc

            area_counter = area_panel = plinth_len = 0.0
            plinth_cat = {c["name"]: 0.0 for c in PLINTH_CATEGORIES}
            cutouts_ue = 0.0
            cut_summary = {k: 0 for k in CUTOUT_PRICES_UE}

            for p in products:
                if p.product_type == "plinth":
                    lm = (p.width / 1000.0) * p.quantity
                    plinth_len += lm
                    if p.plinth_category:
                        plinth_cat[p.plinth_category["name"]] += lm
                else:
                    area = p.get_area_sqm() * p.quantity
                    if p.product_type == "countertop":
                        area_counter += area
                    else:
                        area_panel += area
                for t, c in p.cutouts:
                    cutouts_ue += c * CUTOUT_PRICES_UE[t] * p.quantity
                    cut_summary[t] += c * p.quantity

            total_area = area_counter + area_panel

            edge_price_ue = EDGE_TYPES[edge_type][0]
            edge_cost_ue = total_edge_length_m * edge_price_ue

            mount_ue = total_area * SERVICE_MOUNTING_PER_SQM_UE
            joints_ue = (joints_countertop + joints_panel) * SERVICE_JOINT_PRICE_UE
            undermount_ue = undermount * SERVICE_UNDERMOUNT_SINK_UE
            dropin_ue = dropin * SERVICE_DROPIN_SINK_UE
            plinth_mat_ue = sum([plinth_cat[c["name"]] * c["price_per_m_ue"] for c in PLINTH_CATEGORIES])
            plinth_mount_ue = plinth_len * PLINTH_MOUNTING_PER_M_UE
            service_ue = mount_ue + joints_ue + undermount_ue + dropin_ue + plinth_mount_ue
            labor_ue = cutouts_ue + edge_cost_ue + service_ue
            labor_disc_ue = labor_ue * (disc_labor / 100.0)
            labor_discounted_ue = labor_ue - labor_disc_ue
            labor_rub = labor_discounted_ue * UE_RATE
            plinth_mat_rub = plinth_mat_ue * UE_RATE

            meas_cost = measurement * MEASUREMENT_PRICE_RUB
            deliv_cost = delivery * DELIVERY_PRICE_RUB
            total_cost = mat_cost + plinth_mat_rub + labor_rub + meas_cost + deliv_cost

            res = []
            res.append(f"Бренд: {brand} ({currency})")
            res.append(f"Курс USD: {usd_cb:.2f} | Курс EUR: {eur_cb:.2f}")
            res.append(f"Оптимальный набор листов: {best_desc}")
            res.append(f"Материал до скидки: {mat_full:.2f} руб.")
            if disc_material > 0:
                res.append(f"Скидка на материал ({disc_material}%): -{mat_disc:.2f} руб.")
            res.append(f"Материал: {mat_cost:.2f} руб.")
            if area_counter > 0:
                res.append(f"Площадь столешниц: {area_counter:.3f} м²")
            if area_panel > 0:
                res.append(f"Площадь панелей: {area_panel:.3f} м²")
            if plinth_len > 0:
                res.append(f"Длина плинтусов: {plinth_len:.2f} м")
                for cat in PLINTH_CATEGORIES:
                    if plinth_cat[cat["name"]] > 0:
                        res.append(f"  {cat['name']}: {plinth_cat[cat['name']]:.2f} м x {cat['price_per_m_ue']} у.е. = {plinth_cat[cat['name']]*cat['price_per_m_ue']*UE_RATE:.2f} руб.")
                res.append(f"Материал плинтусов: {plinth_mat_rub:.2f} руб.")
                res.append(f"Монтаж плинтусов: {plinth_mount_ue * UE_RATE:.2f} руб.")
            if total_edge_length_m > 0:
                res.append(f"Кромка {edge_type}: {total_edge_length_m:.2f} м x {edge_price_ue} у.е. = {edge_cost_ue * UE_RATE:.2f} руб.")
            if cutouts_ue > 0:
                res.append("Вырезы:")
                for k, v in cut_summary.items():
                    if v > 0:
                        res.append(f"  {k}: {v} шт. x {CUTOUT_PRICES_UE[k]} у.е. = {v * CUTOUT_PRICES_UE[k] * UE_RATE:.2f} руб.")
            if mount_ue > 0:
                res.append(f"Монтаж: {total_area:.3f} м² x {SERVICE_MOUNTING_PER_SQM_UE} у.е. = {mount_ue*UE_RATE:.2f} руб.")
            if joints_countertop > 0:
                res.append(f"Соединения столешниц: {joints_countertop} шт. = {joints_countertop * SERVICE_JOINT_PRICE_UE * UE_RATE:.2f} руб.")
            if joints_panel > 0:
                res.append(f"Соединения панелей: {joints_panel} шт. = {joints_panel * SERVICE_JOINT_PRICE_UE * UE_RATE:.2f} руб.")
            if undermount > 0:
                res.append(f"Подстольная мойка: {undermount} шт. = {undermount_ue*UE_RATE:.2f} руб.")
            if dropin > 0:
                res.append(f"Накладная мойка: {dropin} шт. = {dropin_ue*UE_RATE:.2f} руб.")
            if disc_labor > 0:
                res.append(f"Скидка на работы ({disc_labor}%): -{labor_disc_ue*UE_RATE:.2f} руб.")
            if meas_cost > 0:
                res.append(f"Замер: {measurement} x {MEASUREMENT_PRICE_RUB} = {meas_cost:.2f} руб.")
            if deliv_cost > 0:
                res.append(f"Доставка: {delivery} x {DELIVERY_PRICE_RUB} = {deliv_cost:.2f} руб.")
            res.append(f"ИТОГО: {total_cost:.2f} руб.")

            st.subheader("Результаты")
            st.text("\n".join(res))

            if best_sheets:
                images_data = []
                for i, (size, sheet_rects) in enumerate(best_sheets):
                    fig = plot_packing(sheet_rects, size[0], size[1], products)
                    st.pyplot(fig)
                    buf = io.BytesIO()
                    fig.savefig(buf, format='png', dpi=150, bbox_inches='tight')
                    buf.seek(0)
                    img_b64 = base64.b64encode(buf.read()).decode()
                    images_data.append((f"Лист {i+1} ({size[0]}x{size[1]})", img_b64))
                    plt.close(fig)

                html_parts = []
                for title, img in images_data:
                    html_parts.append(f"<h3>{title}</h3><img src='data:image/png;base64,{img}' alt='{title}'>")
                full_html = f"""<!DOCTYPE html><html><head><meta charset="UTF-8"></head><body>
                <h2>Результаты расчёта</h2><pre>{"\n".join(res)}</pre>
                {''.join(html_parts)}
                </body></html>"""
                st.download_button("Скачать HTML со всеми листами", full_html, "расчёт.html", "text/html")

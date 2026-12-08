# -*- coding: utf-8 -*-
"""
vocabulary.py - Kho dữ liệu từ vựng của chương trình trắc nghiệm tiếng Anh.

Mỗi từ vựng là một "từ điển" (dict) gồm 3 khóa:
    - "en"    : từ tiếng Anh
    - "vi"    : nghĩa tiếng Việt
    - "chu_de": chủ đề của từ (dùng để chọn phương án nhiễu cùng chủ đề)

Toàn bộ dữ liệu được lưu trong một danh sách (list) TU_VUNG.
Muốn thêm từ mới, chỉ cần thêm một dòng vào danh sách bên dưới.
"""

TU_VUNG = [
    # ------------------- Chủ đề 1: Đồ vật trong lớp học -------------------
    {"en": "table",    "vi": "cái bàn",       "chu_de": "Do vat hoc tap"},
    {"en": "chair",    "vi": "cái ghế",       "chu_de": "Do vat hoc tap"},
    {"en": "pen",      "vi": "cây bút",       "chu_de": "Do vat hoc tap"},
    {"en": "book",     "vi": "quyển sách",    "chu_de": "Do vat hoc tap"},
    {"en": "ruler",    "vi": "cái thước",     "chu_de": "Do vat hoc tap"},
    {"en": "eraser",   "vi": "cục tẩy",       "chu_de": "Do vat hoc tap"},
    {"en": "notebook", "vi": "quyển vở",      "chu_de": "Do vat hoc tap"},
    {"en": "backpack", "vi": "ba lô",         "chu_de": "Do vat hoc tap"},
    {"en": "pencil",   "vi": "bút chì",       "chu_de": "Do vat hoc tap"},
    {"en": "board",    "vi": "cái bảng",      "chu_de": "Do vat hoc tap"},

    # ------------------- Chủ đề 2: Gia đình -------------------
    {"en": "father",       "vi": "bố",            "chu_de": "Gia dinh"},
    {"en": "mother",       "vi": "mẹ",            "chu_de": "Gia dinh"},
    {"en": "brother",      "vi": "anh trai",      "chu_de": "Gia dinh"},
    {"en": "sister",       "vi": "chị gái",       "chu_de": "Gia dinh"},
    {"en": "grandfather",  "vi": "ông",           "chu_de": "Gia dinh"},
    {"en": "grandmother",  "vi": "bà",            "chu_de": "Gia dinh"},
    {"en": "uncle",        "vi": "chú",           "chu_de": "Gia dinh"},
    {"en": "aunt",         "vi": "cô",            "chu_de": "Gia dinh"},

    # ------------------- Chủ đề 3: Động vật -------------------
    {"en": "cat",      "vi": "con mèo",   "chu_de": "Dong vat"},
    {"en": "dog",      "vi": "con chó",   "chu_de": "Dong vat"},
    {"en": "bird",     "vi": "con chim",  "chu_de": "Dong vat"},
    {"en": "fish",     "vi": "con cá",    "chu_de": "Dong vat"},
    {"en": "elephant", "vi": "con voi",   "chu_de": "Dong vat"},
    {"en": "tiger",    "vi": "con hổ",    "chu_de": "Dong vat"},
    {"en": "rabbit",   "vi": "con thỏ",   "chu_de": "Dong vat"},
    {"en": "horse",    "vi": "con ngựa",  "chu_de": "Dong vat"},

    # ------------------- Chủ đề 4: Trái cây -------------------
    {"en": "apple",      "vi": "quả táo",      "chu_de": "Trai cay"},
    {"en": "banana",     "vi": "quả chuối",    "chu_de": "Trai cay"},
    {"en": "orange",     "vi": "quả cam",      "chu_de": "Trai cay"},
    {"en": "mango",      "vi": "quả xoài",     "chu_de": "Trai cay"},
    {"en": "grape",      "vi": "quả nho",      "chu_de": "Trai cay"},
    {"en": "watermelon", "vi": "quả dưa hấu",  "chu_de": "Trai cay"},

    # ------------------- Chủ đề 5: Nghề nghiệp -------------------
    {"en": "teacher",  "vi": "giáo viên",   "chu_de": "Nghe nghiep"},
    {"en": "doctor",   "vi": "bác sĩ",      "chu_de": "Nghe nghiep"},
    {"en": "engineer", "vi": "kỹ sư",       "chu_de": "Nghe nghiep"},
    {"en": "farmer",   "vi": "nông dân",    "chu_de": "Nghe nghiep"},
    {"en": "driver",   "vi": "tài xế",      "chu_de": "Nghe nghiep"},
    {"en": "nurse",    "vi": "y tá",        "chu_de": "Nghe nghiep"},

    # ------------------- Chủ đề 6: Thời tiết -------------------
    {"en": "sunny",  "vi": "trời nắng",   "chu_de": "Thoi tiet"},
    {"en": "rainy",  "vi": "trời mưa",    "chu_de": "Thoi tiet"},
    {"en": "cloudy", "vi": "nhiều mây",   "chu_de": "Thoi tiet"},
    {"en": "windy",  "vi": "có gió",      "chu_de": "Thoi tiet"},
    {"en": "hot",    "vi": "nóng",        "chu_de": "Thoi tiet"},
    {"en": "cold",   "vi": "lạnh",        "chu_de": "Thoi tiet"},
]

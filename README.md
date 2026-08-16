# 🎓 Professional Maktab Test Boti

Telegram orqali test o'tkazish tizimi. Admin test yaratadi, o'quvchilar to'g'ridan-to'g'ri botda ishlaydi.

---

## 🚀 Ishga tushirish

```bash
pip install -r requirements.txt
python bot.py
```

---

## ⚙️ Sozlash (`config.py`)

```python
BOT_TOKEN = "..."       # @BotFather dan olingan token
ADMIN_IDS = [123456]    # Admin Telegram ID raqami
ALLOWED_GROUPS = [...]  # Guruhlar ro'yxati
```

---

## 📄 DOCX Fayl Formati

Test savollarini quyidagi formatda yozing:

```
1. Savol matni?
A) Variant bir
B) To'g'ri variant+
C) Variant uch
D) Variant to'rt

2. Keyingi savol?
A) Javob A+
B) Javob B
C) Javob C
D) Javob D
```

> ✅ To'g'ri javob variantning oxirida `+` belgisi bilan belgilanadi.

---

## 👨‍💼 Admin Imkoniyatlari

| Tugma | Vazifasi |
|-------|---------|
| 📋 Test belgilash | Yangi test yaratish (guruh → vaqt → DOCX) |
| 📊 Natijalar | Testlar bo'yicha natijalarni ko'rish |
| 📄 Testlar ro'yxati | Barcha testlar ro'yxati |
| 👥 O'quvchilar | Guruhlar bo'yicha o'quvchilar soni |

### Test Yaratish Jarayoni (6 qadam):
1. **Guruhni tanlang** — popup ro'yxatdan
2. **Boshlanish sanasi** — YYYY-MM-DD formatida (yoki "Bugun" tugmasi)
3. **Boshlanish vaqti** — HH:MM formatida (yoki tayyor tugmalar: 09:00, 11:00, 14:00)
4. **Tugash sanasi** — YYYY-MM-DD formatida
5. **Tugash vaqti** — HH:MM formatida (yoki tayyor tugmalar)
6. **DOCX faylni yuboring** — test savollar bilan

Test yuklangandan keyin guruh o'quvchilariga **bildirishnoma** yuboriladi.

---

## 🎓 O'quvchi Imkoniyatlari

| Tugma | Vazifasi |
|-------|---------|
| 📋 Topshiriqlar | Faol testlar ro'yxati |
| 📊 Natijalarim | O'tgan testlar natijalari |
| 👤 Profilim | Shaxsiy ma'lumotlar va statistika |

### O'quvchi Test Oqimi:
1. `/start` → Guruh, ism, pasport bilan ro'yxatdan o'tish
2. 📋 Topshiriqlar → Faol testni tanlash
3. Test haqida ma'lumot ko'rish
4. ✅ Boshlash → Savollarni birin-ketin ishlash (A/B/C/D)
5. Natija + guruh reytingi ko'rsatiladi

---

## 🗄️ Ma'lumotlar Bazasi (SQLite)

- `students` — o'quvchilar ro'yxati
- `tests` — yaratilgan testlar
- `questions` — test savollari
- `results` — o'quvchilar natijalari

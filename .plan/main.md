#  Umumiy ma'lumotlar
- Til: Python
- Framework: Flask
- DB: SQLAlchemy

## Loyiha maqsadi
Excel jadvallariga ma'lumot yig'ishni Google sheets'ga nisbatan ma'lumotlarni himoyalangan va bir-birining ma'lumotni ko'rmaydigan va buzmaydigan sayt qurish.
## Ishlash sxemasi
- Hisobga ega foydalanuvchi uchun "/mysheets/" sahifasi (o'zbek tilida) ochiladi. Unda u yaratgan fayllar aks etadi
- Quyi qismda "plus" tugmasi bo'ladi. U bosilganda, yangi fayl yaratishga o'tiladi (/newsheet/)
  - Bu yerda ustunlar yaratiladi, jadval uchun sarlavha beriladi
  - Foydalanuvchi ma'lumot kiritishi uchun qatorlar (line) sonini cheklash imkoni beriladi. Yoki cheksiz deb belgilash mumkin
  - Foydalanuvchi barcha parametrlarni kiritib bo'lib, "Yaratish" tugmasini bosadi. Bunda unikal havola (tasodifiy lotin harflari va raqamlar aralashmasidan ko'pi 20 ta uzunlikdagi) shakllantiriladi va ma'lumotlar bazasida saqlanadi
- Mavjud fayl ustiga bosilganda excel'ga o'xshash jadval hosil bo'ladi va unda ma'lumotlar "editable" bo'lib aks etadi. Foydalanuvchi uni xlsx yoki istasa csv sifatida import qilish imkoniga ega bo'ladi. Yon qismidagi uch nuqtani bosib, u yerdan "Import" -> "CSV" / "Excel" tanlaydi
- Shuningdek, uchta nuqtali kichik menyuda "O'chirish" mavjud bo'ladi va bu faylni serverdan o'chirib tashlaydi
- Bu fayllar (serverda) zip ichida turli alohida fayllar sifatida saqlanadi. Foydalanuvchi xlsx yoki csv import qilayotganda `1-DMTT && 2-DMtt` yoki `1-maktab && 2-maktab` kabilar tartiblanadi. Jadvalda raqam bo'yicha tagma-tag tushishi kerak. (`&&` bu yerda ostidagi katakni bildiradi)

- Havola orqali kirgan har qanday odam yaratuvchi belgilagan ma'lumotlarni kiritadi. Qator qo'shishga ruxsat berilgan bo'lsa qator qo'shish tugmasi bo'ladi
- Yuborish tugmasi bosilganda ma'lumotlar serverga yuboriladi. Server brouzer'ni cookie orqali eslab qoladi va keyinroq foydalanuvchi o'zi kiritgan ma'lumotlarni o'zgartirishiga imkon beradi
- Ma'lumot kirituvchi o'zi kiritgan ma'lumotlarni xlsx sifatida olish imkoniga ega bo'ladi
- Muallifdan boshqa hamma faqat o'zi yozganini ko'radi va tahrirlay oladi

- Istalgan odam /sheets/<sheet_id>/ orqali jadvalga ma'lumot kirita oladi. Muallif uchun "Tahrirlash" tugmasi bo'ladi. U orqali /mysheets/<sheet_id>/ ga yo'naltiriladi va tahrirlay oladi
  - Ustunlarni qayta nomlash, o'chirish, qo'shish
  - Faylni qayta nomlash, havolani yangilash kabi amallarni bajara oladi

- Hisobi yo'q foydalanuvchi / ga so'rov yuborganda sayt afzalliklari haqida yoziladi va hisob ochishga undaladi
- /signin/ va /singup/ mos ravishda hisob ochish va hisob yaratish imkonini beradi

## Dizayn
> Dizayn tungi va kunduzgi bo'ladi
- Asosiy rang: ko'k-binafsha gradiyent

- /assets/css va /assets/js mos ravishda css va js kodlar uchun bo'ladi
- Eng ko'p kerak bo'ladigan dizayn va funksiyalarni mos ravishda main.css va main.js'da saqla

# web-email

Excel’deki firma web adreslerine girip e-posta bulan, sonucu yine Excel olarak veren araç. **Satır sırası değişmez.**

Girdi sütunları: `SİCİL`, `UNVAN`, `WEB`  
Çıktı sütunları: aynıları + `EMAIL`, `EMAIL_TUMU`, `DURUM`

## Kurulum

```bash
python3 -m venv venv
source venv/bin/activate
pip install -r requirements.txt
```

## Kullanım

```bash
python mailbul.py
python mailbul.py --limit 10
python mailbul.py -i firmalar.xlsx -o firmalar_mail.xlsx
python mailbul.py --workers 8
```

Kesilirse aynı komutu tekrar çalıştırın; işlenmiş satırlar atlanır, sıra yine aynı kalır.

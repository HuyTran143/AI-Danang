1. Ten file `PX1.xlsx` nghia la `Phan xuong 1`; tuong tu `PX2.xlsx`, `PX3.xlsx`, ...
2. `Truong ca`: nguoi phu trach phan xuong tai ca do.
3. Mot ca keo dai 8 tieng.
4. Chuong trinh `main.py` doc du lieu dau vao tu thu muc `data` neu thu muc nay ton tai.
5. File bao cao dau ra co ten theo mau `Baocao_TH_yyyyMMdd_HHmmss.xlsx`.
6. Moi lan chay chuong trinh tao mot file log trong thu muc `logs`.
7. Ten file log theo mau `scada_yyyyMMdd_HHmmss.log`.
8. File log ghi lai:
   - Thoi diem bat dau va ket thuc xu ly.
   - Thu muc dau vao va thu muc dau ra.
   - So file `.xlsx` tim thay.
   - Qua trinh doc tung file, tung sheet.
   - So ban ghi da chuan hoa.
   - Ket qua kiem tra du lieu buoc 3.
   - Duong dan file bao cao da tao.
   - Canh bao hoac loi neu co.
9. Co the thay doi thu muc log bang tham so:

```powershell
python main.py --log-dir logs
```

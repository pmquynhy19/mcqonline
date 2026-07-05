# Quiz Online

Day la ban web app co server de hoc sinh lam bai tai nha bang dien thoai/laptop.

## Chay thu tren may

```powershell
cd quiz_online
python -m pip install -r requirements.txt
python app.py
```

Mo:

```text
http://127.0.0.1:5000
```

Trang giao vien:

```text
http://127.0.0.1:5000/admin
```

Mat khau mac dinh:

```text
123456
```

Khi dua len online, hay doi bien moi truong:

```text
ADMIN_PASSWORD=mat-khau-giao-vien-cua-ban
SECRET_KEY=chuoi-bi-mat-bat-ky
```

## Dua len online cho hoc sinh lam tai nha

Voi 100 hoc sinh, nen dung hosting co server that, vi free tier yeu co the cham neu nop bai cung luc.

### Phuong an de thao tac: Render

1. Tao tai khoan Render.
2. Tao repository GitHub chua thu muc `quiz_online`.
3. Tren Render, chon `New Web Service`.
4. Build command:

```text
pip install -r requirements.txt
```

5. Start command:

```text
gunicorn app:app
```

6. Them environment variables:

```text
ADMIN_PASSWORD=mat-khau-giao-vien-cua-ban
SECRET_KEY=chuoi-bi-mat-bat-ky
```

7. Deploy, sau do Render se cho link dang:

```text
https://ten-app.onrender.com
```

## Luu y ve du lieu

Ban hien tai dung SQLite file `submissions.db`.

Neu hosting xoa file khi restart/deploy, ket qua co the mat. De thi that nghiem tuc, nen:

- xuat Excel ngay sau khi thi, hoac
- dung VPS co o dia ben vung, hoac
- nang cap sang PostgreSQL/Supabase.

## Link can gui

Hoc sinh:

```text
https://ten-web-cua-ban/
```

Giao vien:

```text
https://ten-web-cua-ban/admin
```

## Doi de moi

Ban khong can vao GitHub/Render moi lan doi de nua.

### Cach de nhat cho giao vien: upload Word

1. Giao vien vao trang `/admin`.
2. Upload file Word `.docx`.
3. App doc phan chu va tao ban nhap.
4. Cac cau co hinh: giao vien chup/copy hinh tu Word, bam vao o dan hinh cua cau do, roi Ctrl+V.
5. Kiem tra dap an, bam `Tao link bai thi`.
6. Copy link bai thi moi gui hoc sinh.

Quy uoc de app doc Word tot hon:

- Moi cau nen bat dau bang `Cau 1`, `Cau 2`, ...
- Lua chon ABCD nen viet dang `A.`, `B.`, `C.`, `D.`
- Cau dung/sai nen viet cac y dang `a)`, `b)`, `c)`, `d)`
- Neu co dap an trong Word, ghi mot dong `Dap an: A` hoac `Dap an: D S D S`

### Cach du phong: upload ZIP

Moi lan doi de, lam theo thu tu nay:

1. Dua file Word de thi va dap an cho AI.
2. Yeu cau AI tao 1 file ZIP gom `exam.json` va thu muc `assets` neu de co hinh.
3. Vao trang giao vien `/admin`.
4. Upload file ZIP do.
5. Copy link bai thi moi gui hoc sinh.

Ket qua moi bai thi duoc tach rieng, khong bi lan voi nhau.

File Excel xuat ra gom:

- `Tong hop`: moi hoc sinh 1 dong.
- `Chi tiet`: moi cau cua moi hoc sinh 1 dong.
- Moi hoc sinh co them 1 sheet rieng.

## Prompt mau cho AI chuyen Word sang JSON

```text
Hay chuyen file Word de thi va file dap an nay thanh 1 goi ZIP de upload len web thi.
Yeu cau:
- Trong ZIP phai co file exam.json o ngoai cung.
- Neu de co hinh, tao thu muc assets va dua hinh vao do.
- Trong exam.json, moi anh ghi dang "images": ["assets/ten_hinh.png"].
- File exam.json phai dung cau truc cua exam_template.json.
- Giu dung thu tu cau hoi.
- Cau ABCD dung type "multiple_choice".
- Cau dung/sai gom 4 y dung type "true_false_group".
- Cau dien khuyet dung type "fill_blank".
- Dap an dung lay tu file dap an.
- Chi tra ve file ZIP hoan chinh, khong can giai thich dai.
```

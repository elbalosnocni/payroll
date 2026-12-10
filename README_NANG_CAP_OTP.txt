PAYROLLSYNC - NANG CAP DANG NHAP THEO CITIZENID + LICH SU MA NHAN VIEN + TU RESET OTP
====================================================================================

1. THAY DOI CHINH
-----------------
- Dang nhap nhan vien bang CitizenID (cot C trong Employees) + mat khau.
- CitizenID la khoa tai khoan on dinh; EmployeeCode chi la ma nghiep vu va co the thay doi.
- Khi dong bo, neu CitizenID da ton tai thi cap nhat EmployeeCode tren dong tai khoan cu,
  khong tao tai khoan moi, khong reset PasswordHash/PasswordSalt/MustChangePassword.
- Dong bo khong trung lap nhan vien theo CitizenID; chi fallback EmployeeCode neu nguon
  khong co CitizenID hop le.
- Session nhan vien luu CitizenID, khong phu thuoc EmployeeCode.
- Tra cuu Payroll theo CitizenID cot C de lay ca cac thang co EmployeeCode cu va moi.
- Tu tao tab EmployeeCodeHistory, luu cac ma nhan vien cu khi ma thay doi. Tab nay duoc
  dung bo sung de tim cac dong Payroll cu chua co CitizenID (cot C trong Payroll bi trong).
- Cac tai khoan trung CitizenID da phat sinh tu phien ban cu duoc uu tien chon ban ghi Active,
  sau do uu tien ban ghi da doi mat khau; khi doi/reset mat khau cap nhat tat ca dong trung
  CitizenID de tranh tai khoan cu bi dung lai.
- Quen mat khau: nhap CitizenID + so dien thoai da dang ky, nhan OTP SMS qua eOTP, xac minh
  OTP va tao mat khau moi. Khong can Admin va khong can biet EmployeeCode.
- OTP co han 5 phut; gioi han gui lai 60 giay va toi da 5 yeu cau/6 gio theo CitizenID.
- Reset thanh cong thu hoi cac session cua nhan vien va ghi AuditLogs.

2. CAU TRUC EMPLOYEES
---------------------
A EmployeeCode
B FullName
C CitizenID  <-- khoa dang nhap, can giu du 12 chu so va dinh dang Text
D Department
E Section
F Position
G PasswordHash
H PasswordSalt
I MustChangePassword
J Active
K UpdatedAt
L PhoneNumber

3. CAU HINH OTP
---------------
Neu da cau hinh eOTP tu goi truoc thi giu nguyen:
- EASYOTP_API_KEY
- EASYOTP_API_SECRET

Hai gia tri nay phai nam trong Apps Script > Project Settings > Script Properties,
khong dat trong index.html, VBA hay Google Sheets.
Neu chua cau hinh: tao project tren eOTP, lay API Key/Secret, bat test mode va kiem tra
OTP SMS truoc khi mo cho toan bo nhan vien. Phi SMS/quota theo tai khoan eOTP.

4. TRIEN KHAI AN TOAN
---------------------
1. Sao luu Google Sheet va Apps Script hien tai.
2. Mo Apps Script dang duoc PayrollSync su dung, thay toan bo Code.gs bang Code.gs trong ZIP.
3. Thay index.html tren GitHub Pages bang index.html trong ZIP.
4. Khong can sua VBA/PayrollSync.bas neu chi nang cap dang nhap va truy van; payload dong bo
   hien tai da gui CitizenID va PhoneNumber. Neu ban VBA dang dung khong gui CitizenID cot C,
   can cap nhat VBA truoc khi trien khai.
5. Deploy Apps Script > Manage deployments > Edit > New version > Deploy. Giu URL /exec.
6. Mo web app va kiem tra dang nhap, doi mat khau, quen mat khau OTP.
7. Khi dong bo tiep theo, he thong tu tao tab EmployeeCodeHistory neu chua co.

5. KIEM THU BAT BUOC
--------------------
A. Nhan vien co EmployeeCode cu, CitizenID 12 so, da co mat khau rieng:
   - Dong bo file moi co EmployeeCode moi nhung cung CitizenID.
   - Employees phai cap nhat ma moi tren dong tai khoan hien co; Hash/Salt khong doi.
   - Dang nhap bang CitizenID + mat khau cu thanh cong.
   - Xem duoc cac thang Payroll cu co cung CitizenID.
B. Kiem tra lich su Payroll:
   - Cac dong Payroll cu co CitizenID: phai hien du cac thang, khong phu thuoc EmployeeCode.
   - Cac dong Payroll cu khong co CitizenID: chi tim lai duoc neu EmployeeCode cu da duoc
     ghi vao EmployeeCodeHistory tu luc cap nhat ma; du lieu cu hon can doi soat va bo sung
     thu cong EmployeeCodeHistory theo cap CitizenID - EmployeeCode.
C. Quen mat khau:
   - Dung CitizenID va dung so dien thoai cot L: nhan OTP, xac minh, dat mat khau moi.
   - Sai so dien thoai/CitizenID: giao dien chi hien thong diep chung.
   - Sau reset, session cu khong con su dung duoc.
D. Nhan vien Active=FALSE khong duoc dang nhap va khong duoc reset OTP.
E. Thu tai khoan co CitizenID bat dau bang so 0; cot C phai la Text/du 12 so.

6. LUU Y DU LIEU CU
-------------------
- Khong xoa hay ghi de tab Payroll khi nang cap.
- Neu mot nhan vien da doi ma truoc khi ban cai ban nay, va Payroll cu co CitizenID cot C,
  he thong van tim duoc lich su theo CitizenID.
- Neu Payroll cu thieu CitizenID, can them dong vao EmployeeCodeHistory voi CitizenID va
  EmployeeCode cu. Khong tu dong suy doan ma cu de tranh gan nham luong cho nguoi khac.
- Nen kiem tra cac dong Employees trung CitizenID sau lan dong bo dau tien. Code da uu tien
  chon tai khoan Active va dong da doi mat khau, nhung khong tu dong xoa dong cu de tranh mat
  dau vet.

7. BAO MAT CAN LAM TRUOC KHI MO RONG
-----------------------------------
- Thay SYNC_API_KEY, SETUP_KEY va thong tin Admin mac dinh neu cac gia tri cu tung duoc chia se.
- Khong gui cong khai file chua secret.
- Gioi han OTP hien tai theo CitizenID; neu he thong public rong, nen bo sung CAPTCHA va
  gioi han theo IP/thiet bi.
- Bao ve quyen truy cap Google Sheet Employees/Payroll vi day la du lieu ca nhan va tien luong.

8. NANG CAP LIEN KET GMAIL + OTP (PHIEN BAN MO RONG)
---------------------------------------------------
- Employees duoc them 3 cot cuoi: Email, EmailVerified, EmailUpdatedAt. Cac cot cu duoc giu nguyen vi tri.
- Sau khi dang nhap thanh cong (va hoan tat doi mat khau bat buoc neu co), nhan vien chua co Gmail se duoc chuyen den trang dang ky Gmail.
- Chi chap nhan dia chi @gmail.com. Backend chi gui OTP, va chi ghi Email sau khi OTP dung.
- OTP Gmail co hieu luc 5 phut, toi da 5 lan nhap sai, gui lai sau 60 giay va gioi han 5 yeu cau/6 gio theo CitizenID va muc dich.
- Quen mat khau: CitizenID + OTP gui den Gmail da xac minh. Reset thanh cong se thu hoi session va ghi AuditLogs.
- Neu chua co Gmail da xac minh: nhan vien lien he HR. HR phai doi chieu giay to/xac minh truc tiep, sau do Admin cap ma khoi phuc mot lan (hieu luc 30 phut). Nhan vien dung ma nay de dat mat khau lan dau; cac lan sau dung Gmail OTP.
- Doi Gmail tu giao dien nhan vien: OTP duoc gui den Gmail cu. Nhan vien tu doi toi da 1 lan/30 ngay. Truong hop mat quyen truy cap Gmail cu, HR co the cap nhat sau khi xac minh danh tinh.
- Moi Gmail chi duoc lien ket voi mot CitizenID. Backend kiem tra trung lap va dung ScriptLock khi ghi lien ket.
- Admin > Bao cao Gmail hien thi da xac minh/chua xac minh/chua dang ky; tu day HR co the cap ma khoi phuc lan dau hoac cap nhat Gmail sau xac minh.
- Cac su kien gui/xac minh/doi Gmail, khoi phuc mat khau, HR phe duyet va xem bao cao duoc ghi vao AuditLogs.

TRIEN KHAI PHAN GMAIL:
1. Sao luu Apps Script va Google Sheet truoc khi cap nhat.
2. Thay Code.gs va index.html bang ban moi.
3. Trong Apps Script, chay/Deploy va chap nhan quyen gui email (MailApp). OTP duoc gui tu tai khoan Google so huu Apps Script; can kiem tra quota gui mail cua tai khoan.
4. Deploy Web App bang New version. Giu nguyen URL /exec.
5. Kiem thu bang tai khoan nhan vien test: dang nhap -> dang ky Gmail -> nhan OTP -> xac minh -> dang xuat -> quen mat khau -> OTP Gmail -> reset.
6. Kiem thu Gmail trung voi CitizenID khac, OTP sai/het han, gui lai som, nhan vien inactive, doi Gmail bang OTP Gmail cu va doi Gmail qua HR.
7. HR chi cap ma khoi phuc sau khi xac minh danh tinh ngoai he thong. Khong gui ma qua cung kenh cong khai; ma chi hien mot lan va het han sau 30 phut.

Luu y: Gmail OTP thay the luong giao dien quen mat khau SMS cu. Cac endpoint SMS cu van duoc giu trong Code.gs de tranh pha vo tich hop cu, nhung index.html moi khong goi chung.


9. BAN SUA LOI GMAIL OTP / SECURITY V4
--------------------------------------
- Phan loai loi gui mail: thieu quyen MailApp, het quota, dia chi nhan khong hop le;
  chi tiet loi ky thuat duoc ghi trong Apps Script > Executions/Execution log.
- Them ham diagnoseGmailOtpService() de kiem tra quyen MailApp va quota con lai.
- Backend khong tra du lieu Payroll neu nhan vien chua doi mat khau bat buoc hoac
  chua xac minh Gmail; API getPayroll cung tu choi tai khoan chua xac minh Gmail.
- Sau khi xac minh Gmail thanh cong, giao dien tu tai lai du lieu luong.

KHI GAP LOI KHONG GUI DUOC OTP:
1. Mo dung Apps Script dang duoc deploy cho PayrollSync.
2. Trong Apps Script Editor, chon ham diagnoseGmailOtpService va bam Run.
3. Lan dau, Google se yeu cau cap quyen; chon Review permissions va cho phep quyen gui email.
4. Xem Execution log: remainingDailyRecipients phai lon hon 0. Neu ham bao loi quyen,
   kiem tra tai khoan dang chay va cap quyen lai.
5. Deploy > Manage deployments > Edit > New version > Deploy. Neu Web App dung Execute as:
   User accessing the web app, nhan vien se khong the tu cap quyen MailApp; hay chon
   Execute as: Me (tai khoan chu so huu Apps Script) va cap quyen MailApp cho tai khoan do.
6. Gui thu den mot Gmail hop le. Kiem tra ca Inbox, Spam va Promotions.
7. Neu quota = 0, doi quota Google duoc cap lai; khong gui lap lai lien tuc vi se tang gioi han.

LUONG DANG NHAP SAU NANG CAP:
- Tai khoan da doi mat khau truoc day va chua co Gmail xac minh: dang nhap thanh cong ->
  bat buoc dang ky Gmail -> nhap OTP -> xac minh -> moi duoc vao trang luong.
- Tai khoan lan dau con mat khau mac dinh: dang nhap -> doi mat khau bat buoc -> dang ky
  Gmail -> nhap OTP -> xac minh -> vao trang luong.
- Tai khoan da co Gmail xac minh: dang nhap binh thuong, khong bi hoi dang ky lai.


10. BAN V6 - TOI UU GMAIL/OTP, NUT BAT TAT TRONG ADMIN, TIET KIEM QUOTA MAIL
---------------------------------------------------------------------------
MUC TIEU: giam so email gui di (MailApp ~100 nguoi nhan/ngay voi Gmail thuong).

A. Nut bat/tat trong Admin > "Cai dat Gmail"
   - "Bat yeu cau nhan vien cung cap Gmail": TAT = he thong khong hoi Gmail, khong gui OTP
     xac minh/doi Gmail. Nhan vien da xac minh Gmail van quen mat khau bang OTP binh thuong.
   - "Cho phep bo qua, xem phieu luong truoc": TAT = nhan vien phai nhap Gmail (khong can OTP)
     moi xem duoc phieu luong.
   - Gia tri luu trong Script Properties (PAYROLL_SETTINGS_V1), co hieu luc ngay. Mac dinh
     trong CONFIG.DEFAULT_SETTINGS. Moi thay doi duoc ghi AuditLogs (SETTINGS_UPDATED).
   - Trang cai dat hien: han muc email con lai hom nay, so OTP da gui hom nay.

B. Nhap Gmail truoc, xac minh OTP sau
   - Nhan vien chi can NHAP VA LUU Gmail (action saveEmployeeEmail) -> khong gui email, xem
     luong ngay. Gmail luu o trang thai EmailVerified = FALSE.
   - Xac minh OTP la buoc rieng (nut "Gui OTP xac minh Gmail" trong the "Thong tin Gmail khoi
     phuc"), lam luc nao cung duoc.
   - Gmail CHUA xac minh khong dung duoc de quen mat khau (van phai co OTP/HR nhu truoc).
   - Gmail nhap tam khong chan nguoi khac; chi Gmail DA xac minh moi la "da co chu" (tranh bi
     chiem dung Gmail cua nguoi khac). Ai xac minh truoc thi duoc giu.
   - Server khong con tin co skipEmail tu trinh duyet; viec co cho xem luong hay khong do
     server quyet dinh theo cai dat Admin.

C. Gioi han gui OTP (ben vung, khong mat khi cache het han)
   - OTP xac minh/doi Gmail: toi da 1 lan/ngay/nhan vien (CONFIG.EMAIL_VERIFY_OTP_PER_DAY).
   - OTP quen mat khau: toi da 3 lan/ngay/nhan vien (CONFIG.RESET_OTP_PER_DAY) + cach nhau 60s.
   - Luu bang Script Properties (khoa "otpq_..."), tinh theo ngay gio Asia/Ho_Chi_Minh,
     tu don dep bo dem cua ngay cu. Dat trong lock nen 2 yeu cau cung luc khong vuot han muc.
   - Gui mail loi (het quota, thieu quyen...) KHONG tinh la da dung luot cua nhan vien.
   - Giu quota cho quen mat khau: khi quota con <= CONFIG.EMAIL_VERIFY_QUOTA_RESERVE (20),
     tam dung OTP xac minh Gmail; OTP quen mat khau van gui binh thuong.
   - OTP xac minh Gmail co hieu luc 30 phut (CONFIG.VERIFY_OTP_TTL_SECONDS) vi chi gui 1 lan/ngay.
   - Neu nhan vien tai lai trang, server tu tim lai OTP dang cho theo CitizenID nen van nhap
     ma duoc (khong can giu challengeId tren trinh duyet).

D. Nhac nhan vien kiem tra Spam
   - Sau khi gui OTP, giao dien hien thong bao nhac kiem tra Thu rac (Spam) va Quang cao
     (Promotions) trong Gmail, va noi ro "hom nay khong the gui them".
   - Nut gui bi khoa ngay khi bam (chan bam nhieu lan), va khoa ca ngay neu da gui hom nay.
   - Man hinh quen mat khau: nut "Gui lai OTP" khoa 60 giay sau khi gui.

E. Toi uu khac
   - Kiem tra trung Gmail chi doc cot C..N thay vi ca bang; tim dong de ghi Gmail chi doc cot C.
   - Bo logic chan xem luong theo EmailVerified o login/getPayroll (do Admin quyet dinh).

TRIEN KHAI V6:
1. Sao luu Apps Script va Google Sheet.
2. Thay toan bo Code.gs trong Apps Script bang Code.gs trong ZIP. Thay index.html tren GitHub Pages.
3. Deploy > Manage deployments > Edit > New version > Deploy (giu URL /exec).
   Khong can sua VBA/Excel. Khong can them cot nao trong Sheet.
4. Dang nhap Admin > "Cai dat Gmail": kiem tra 2 nut va thong ke quota.
5. Kiem thu bang tai khoan test:
   a. Nhan vien chua co Gmail dang nhap -> nhap Gmail -> xem luong ngay (khong nhan mail).
   b. Trong the Gmail: bam "Gui OTP xac minh" -> nhan mail (kiem tra Spam) -> nhap OTP -> xac minh.
   c. Bam gui lan 2 cung ngay -> bi chan, thong bao nhac Spam / thu lai ngay mai.
   d. Tai lai trang sau khi gui OTP -> van nhap duoc OTP.
   e. Admin tat "Bat yeu cau Gmail" -> nhan vien dang nhap khong bi hoi Gmail, the Gmail an.
   f. Admin tat "Cho phep bo qua" -> nhan vien chua co Gmail phai nhap Gmail moi xem luong.
   g. Quen mat khau voi Gmail da xac minh van hoat dong khi tat yeu cau Gmail.
6. Tuy chinh gioi han: sua CONFIG trong Code.gs (EMAIL_VERIFY_OTP_PER_DAY, RESET_OTP_PER_DAY,
   EMAIL_VERIFY_QUOTA_RESERVE, VERIFY_OTP_TTL_SECONDS) roi Deploy lai.
   De cap lai luot cho 1 nhan vien trong ngay: Apps Script > Project Settings > Script Properties,
   xoa khoa "otpq_VERIFY_..." / "otpq_RESET_..." tuong ung (khoa da bam, khong doc truc tiep CitizenID).

LUU Y BAO MAT: CONFIG trong Code.gs van chua SYNC_API_KEY, SETUP_KEY va mat khau Admin mac dinh.
Neu ZIP nay tung duoc gui cho nguoi khac, hay doi cac gia tri nay va dat lai mat khau Admin.

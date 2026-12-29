# Dựng mã đưa lên Google:
#   python3 dung.py that <thư mục>        : link GV, TA (hỏi mã), ghi file nội bộ thật
#   python3 dung.py that <thư mục> thang  : link riêng của cô (Only myself), vào thẳng, ghi file thật
#   python3 dung.py thu <thư mục> thang   : bản thử của cô (Only myself), đọc dữ liệu web thật, KHÔNG lưu gì
import sys,os
# ID sheet Profile GV đọc từ rieng.json (không đưa lên GitHub): {"FILE_PROFILE": "..."}
import json
kieu,o=sys.argv[1:3];thang=len(sys.argv)>3 and sys.argv[3]=='thang';s=open('Ma.gs').read()
assert kieu in('that','thu') and (kieu=='that' or thang)
def doi(a,b):
    global s
    assert s.count(a)==1,a; s=s.replace(a,b)
if kieu=='thu':
    doi("var BAN_THU = false;","var BAN_THU = true;")
P=json.load(open('rieng.json'))['FILE_PROFILE'];assert len(P)>25;doi("var FILE_PROFILE = '';","var FILE_PROFILE = '%s';"%P)
s=("// BẢN THỬ: chỉ đọc, không lưu.\n" if kieu=='thu' else "// BẢN THẬT: ghi vào file nội bộ các lớp.\n")+s
# Chỉ các hàm trang web gọi mới lộ ra ngoài, hàm khác nằm trong NB_ nên người ngoài không gọi được bằng google.script.run.
MO=['doGet','moDau','tongHop','moBuoi','luuBuoi','xemThongKe','xemDiem','thongKeLop','ghiTinWeb','nhanSuNay','baoDen','dsNguoi','suaNguoi','giaoCover','boCover','ghiTin','caiDat']
s="var NB_ = (function () {\n"+s+"\nreturn { "+', '.join(m+': '+m for m in MO)+" };\n})();\n"+'\n'.join('function %s() { return NB_.%s.apply(null, arguments); }'%(m,m) for m in MO if m!='caiDat')+'\n'
if thang: doi('var VAO_THANG = false;','var VAO_THANG = true;')
os.makedirs(o,exist_ok=True);open(o+'/Ma.gs','w').write(s);open(o+'/Trang.html','w').write(open('Trang.html').read())

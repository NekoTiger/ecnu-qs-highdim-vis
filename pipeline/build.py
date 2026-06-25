# -*- coding: utf-8 -*-
"""
数据管线：QS2026.xlsx → web/data.js
步骤：解析三行合并表头 → 取九项指标 → z-score 标准化 → UMAP 降维 → 导出。
依赖：numpy, umap-learn  (pip install numpy umap-learn)
说明：UMAP 只在此处离线跑一次，前端不跑降维算法，保证可复现、可演示。
"""
import zipfile, json, os
from xml.etree import ElementTree as ET
import numpy as np
import umap

HERE = os.path.dirname(os.path.abspath(__file__))
XLSX = os.path.join(HERE, "QS2026.xlsx")
OUT  = os.path.join(HERE, "..", "web", "data.js")

# 九项指标在 xlsx 中的列字母（第3行子表头为 *_SCORE）
INDS = [("AR","K","学术声誉"),("ER","M","雇主声誉"),("FSR","O","师生比"),
        ("CPF","Q","师均引用"),("IFR","S","国际教师"),("ISR","U","国际学生"),
        ("IRN","Y","国际研究网络"),("EO","AA","就业成果"),("SUS","AC","可持续")]
COL_NAME, COL_LOC, COL_RANK, COL_OVERALL = "D", "E", "B", "AE"

# 上海主要高校（用于平行坐标近景默认集合）
SHANGHAI = ["Fudan","Shanghai Jiao Tong","Tongji","East China Normal",
            "East China University of Science","Shanghai University","Donghua",
            "Shanghai University of Finance","Shanghai International Studies",
            "University of Shanghai for Science"]

# 985 工程高校（按数据集中出现的精确英文名匹配；QS 未收录的少数 985 不在此列）
C985 = {
    "Peking University","Tsinghua University","Fudan University","Shanghai Jiao Tong University",
    "Zhejiang University","Nanjing University","University of Science and Technology of China",
    "Harbin Institute of Technology","Xi'an Jiaotong University","Beihang University (former BUAA)",
    "Beijing Institute of Technology","Beijing Normal University","Nankai University","Tianjin University",
    "Dalian University of Technology","Jilin University","Tongji University","Southeast University, China",
    "Wuhan University","Huazhong University of Science and Technology","Hunan University","Central South University",
    "Sun Yat-sen University","South China University of Technology","Sichuan University","Chongqing University",
    "University of Electronic Science and Technology of China","Northwestern Polytechnical University",
    "Lanzhou University","Shandong University","Ocean University of China","Xiamen University",
    "China Agricultural University","East China Normal University",
}
def norm(s): return s.replace("’","'")   # 统一弯引号（人大校名）
C985 = {norm(x) for x in C985}

# 中国大陆高校英文名 → 中文名（用于点标签/tooltip 显示）
ZH = {
    "Beihang University (former BUAA)":"北京航空航天大学","Beijing Foreign Studies University":"北京外国语大学",
    "Beijing Institute of Technology":"北京理工大学","Beijing Jiaotong University":"北京交通大学",
    "Beijing Normal University":"北京师范大学","Beijing University of Chemical Technology":"北京化工大学",
    "Beijing University of Posts and Telecommunications":"北京邮电大学","Beijing University of Technology":"北京工业大学",
    "Central South University":"中南大学","China Agricultural University":"中国农业大学",
    "China University of Geosciences":"中国地质大学","China University of Petroleum":"中国石油大学",
    "China University of Political Science and Law":"中国政法大学","Chongqing University":"重庆大学",
    "Dalian University of Technology":"大连理工大学","Donghua University":"东华大学",
    "East China Normal University":"华东师范大学","East China University of Science and Technology":"华东理工大学",
    "Fudan University":"复旦大学","Harbin Engineering University":"哈尔滨工程大学",
    "Harbin Institute of Technology":"哈尔滨工业大学","Huazhong Agricultural University":"华中农业大学",
    "Huazhong University of Science and Technology":"华中科技大学","Hunan University":"湖南大学",
    "Jilin University":"吉林大学","Jinan University (China)":"暨南大学","Lanzhou University":"兰州大学",
    "Nanjing University":"南京大学","Nanjing University of Aeronautics and Astronautics":"南京航空航天大学",
    "Nankai University":"南开大学","Northwest University (China)":"西北大学",
    "Northwestern Polytechnical University":"西北工业大学","Ocean University of China":"中国海洋大学",
    "Peking University":"北京大学","Renmin (People's) University of China":"中国人民大学",
    "Shandong University":"山东大学","Shanghai International Studies University":"上海外国语大学",
    "Shanghai Jiao Tong University":"上海交通大学","Shanghai Normal University":"上海师范大学",
    "Shanghai University":"上海大学","Shanghai University of Finance and Economics":"上海财经大学",
    "Shenzhen University":"深圳大学","Sichuan University":"四川大学","Soochow University":"苏州大学",
    "South China University of Technology":"华南理工大学","Southeast University, China":"东南大学",
    "Southern University of Science and Technology (SUSTech)":"南方科技大学","Southwest University":"西南大学",
    "Sun Yat-sen University":"中山大学","Tianjin University":"天津大学","Tongji University":"同济大学",
    "Tsinghua University":"清华大学","University of Electronic Science and Technology of China":"电子科技大学",
    "University of International Business and Economics":"对外经济贸易大学",
    "University of Science and Technology Beijing":"北京科技大学",
    "University of Science and Technology of China":"中国科学技术大学","Wuhan University":"武汉大学",
    "Xi'an Jiaotong University":"西安交通大学","Xi'an Jiaotong-Liverpool University":"西交利物浦大学",
    "Xiamen University":"厦门大学","Zhejiang University":"浙江大学",
}
ZH = {norm(k):v for k,v in ZH.items()}

def load_rows():
    z = zipfile.ZipFile(XLSX)
    ns = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
    ss = []
    for si in ET.fromstring(z.read("xl/sharedStrings.xml")).findall(ns+"si"):
        ss.append("".join(t.text or "" for t in si.iter(ns+"t")))
    sheet = ET.fromstring(z.read("xl/worksheets/sheet1.xml"))
    rows = sheet.find(ns+"sheetData").findall(ns+"row")
    def cv(c):
        v = c.find(ns+"v")
        if v is None: return ""
        return ss[int(v.text)] if c.get("t")=="s" else v.text
    out = []
    for r in rows[3:]:               # 跳过 3 行合并表头
        d = {}
        for c in r.findall(ns+"c"):
            col = "".join(ch for ch in c.get("r") if ch.isalpha())
            d[col] = cv(c)
        out.append(d)
    return out

def num(x):
    try: return float(x)
    except: return None

def is_china(loc):
    return loc == "China (Mainland)"

def is_sh(name):
    return any(s in name for s in SHANGHAI)

def main():
    rows = load_rows()
    recs = []
    for d in rows:
        name = d.get(COL_NAME,"").strip()
        if not name: continue
        vals = [num(d.get(col)) for _,col,_ in INDS]
        if any(v is None for v in vals): continue        # 丢弃指标不全的学校
        recs.append({"name":name, "loc":d.get(COL_LOC,"").strip(),
                     "rank":d.get(COL_RANK,""), "overall":num(d.get(COL_OVERALL)),
                     "vals":vals})
    print(f"指标齐全的学校：{len(recs)}")

    def zscore(mat):
        m = np.array(mat, float); mu = m.mean(0); sd = m.std(0); sd[sd==0] = 1
        return (m-mu)/sd

    def run_umap(pool, nn):
        emb = umap.UMAP(n_neighbors=nn, min_dist=0.3, random_state=42)\
                  .fit_transform(zscore([r["vals"] for r in pool]))
        return emb

    def pack(pool, emb):
        out = []
        for r,e in zip(pool, emb):
            out.append({"name":r["name"], "x":round(float(e[0]),3), "y":round(float(e[1]),3),
                        "ecnu":"East China Normal" in r["name"],
                        "shanghai":is_sh(r["name"]), "china":is_china(r["loc"]),
                        "c985":norm(r["name"]) in C985,
                        "zh":ZH.get(norm(r["name"]), r["name"]),
                        "rank":r["rank"], "overall":r["overall"], "vals":r["vals"]})
        return out

    china  = [r for r in recs if is_china(r["loc"])]
    print(f"中国大陆：{len(china)}  | 上海：{sum(is_sh(r['name']) for r in recs)}")

    data = {
        "inds":   [n for _,_,n in INDS],
        "indAbbr":[a for a,_,_ in INDS],
        "umapCN":  pack(china, run_umap(china, 8)),   # 主图：中国大陆
        "umapG":   pack(recs,  run_umap(recs, 15)),   # 备选：全球大池子
    }
    with open(OUT, "w", encoding="utf-8") as f:
        f.write("// 由 pipeline/build.py 生成，请勿手改\nwindow.QS = ")
        json.dump(data, f, ensure_ascii=False)
        f.write(";\n")
    print(f"已写出 {OUT}：中国 {len(data['umapCN'])} 点 / 全球 {len(data['umapG'])} 点")

if __name__ == "__main__":
    main()

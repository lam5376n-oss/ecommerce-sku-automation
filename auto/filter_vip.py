# -*- coding: utf-8 -*-
"""鞋服商品：解禁上架 / 禁售下架 筛选
用法:
  python filter_vip.py --master <母表.xlsx> --out-dir <输出目录> [--dabo <达播锁零名单.xlsx>] <当日表1.xlsx> [当日表2 ...]
规则:
  1) 达播锁零（按货号，最高优先级）: 尺码下线 -> 解禁上架（库存0也上）; 尺码上线 -> 不动
  2) 活动款 & 尺码上线 & 可售库存<=0 -> 禁售下架
  3) 活动款 & 尺码下线 & 可售库存>0  -> 解禁上架
"""
import argparse, os, re, sys
import pandas as pd

def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('--master', required=True)
    ap.add_argument('--out-dir', required=True)
    ap.add_argument('--dabo', default='')
    ap.add_argument('files', nargs='+')
    a = ap.parse_args()

    m = pd.read_excel(a.master, dtype=str)
    m.columns = [str(c).replace('\n', '').replace(' ', '') for c in m.columns]
    if '商品ID' not in m.columns or '上下架备注' not in m.columns:
        raise SystemExit('母表缺少 商品ID / 上下架备注 列：%s' % list(m.columns))
    note = dict(zip(m['商品ID'].astype(str).str.strip(), m['上下架备注'].astype(str).str.strip()))

    frames = []
    for f in a.files:
        d = pd.read_excel(f, sheet_name=0, dtype=str)
        d['__file'] = os.path.basename(f)
        frames.append(d)
    d = pd.concat(frames, ignore_index=True, sort=False)
    before = len(d)
    if '尺码ID' in d.columns:
        d = d.drop_duplicates(subset=['尺码ID'], keep='first')
        dedup_by = '尺码ID'
    else:
        d = d.drop_duplicates(subset=['商品ID', 'P_SKU'], keep='first')
        dedup_by = '商品ID+P_SKU'
    print('批次文件 %d 个，合并去重前 %d 行 -> 去重后 %d 行（按 %s 去重）' % (len(a.files), before, len(d), dedup_by))
    for col in ['商品ID', 'P_SKU', '条码', '已绑定档期', '尺码状态']:
        if col not in d.columns:
            raise SystemExit('当日表缺少列 %s（文件：%s）' % (col, a.files[0]))

    d['_k'] = pd.to_numeric(d['可售库存'], errors='coerce') if '可售库存' in d.columns else float('nan')
    d['_note'] = d['商品ID'].astype(str).str.strip().map(note).fillna('')
    d['_hh'] = d['货号'].astype(str).str.strip().str.upper() if '货号' in d.columns else ''

    lock = set()
    if a.dabo and os.path.exists(a.dabo):
        x = pd.read_excel(a.dabo, dtype=str)
        x.columns = [str(c).strip() for c in x.columns]
        col = '货号' if '货号' in x.columns else x.columns[0]
        lock = set(x[col].dropna().astype(str).str.strip().str.upper()) - {''}
    islock = d['_hh'].isin(lock) if len(lock) else pd.Series(False, index=d.index)
    isact = d['_note'] == '活动款'
    online = d['尺码状态'] == '尺码上线'
    offline = d['尺码状态'] == '尺码下线'

    act = pd.Series('', index=d.index)
    act[islock & offline] = '解禁(达播锁零)'
    act[islock & online] = '不动(达播锁零)'
    act[~islock & isact & online & (d['_k'] <= 0)] = '禁售下架'
    act[~islock & isact & offline & (d['_k'] > 0)] = '解禁上架'

    # 活动价 = 到手价 - 唯品价（仅用于全零预警）
    if '唯品价' in d.columns and '到手价' in d.columns:
        v = pd.to_numeric(d['唯品价'], errors='coerce'); t = pd.to_numeric(d['到手价'], errors='coerce')
        d['_hj'] = (t - v).round(2)
    else:
        d['_hj'] = float('nan')
    zero = d[(act == '禁售下架') & (d['_hj'].abs() < 0.005)]

    out = a.out_dir
    os.makedirs(out, exist_ok=True)
    import datetime, shutil

    def cols(df, label):
        c = [x for x in ['商品ID', 'P_SKU', '条码', '已绑定档期'] if x in df.columns]
        r = df[c].copy()
        r['备注'] = label
        return r.fillna('')

    up = cols(d[act.isin(['解禁上架', '解禁(达播锁零)'])], '解禁上架')
    dn = cols(d[act == '禁售下架'], '禁售下架')

    now = datetime.datetime.now().strftime('%Y-%m-%d %H:%M:%S')
    src_names = ' + '.join(os.path.basename(x) for x in a.files)
    base_info = [
        ('生成方式', 'AI 自动生成（商品上下架一键脚本）'),
        ('生成时间', now),
        ('母表', os.path.basename(a.master)),
        ('源导出文件', '%d 个：%s' % (len(a.files), src_names)),
        ('合并去重', '去重前 %d 行 -> 去重后 %d 行（按 %s）' % (before, len(d), dedup_by)),
        ('活动款行数', str(int(isact.sum()))),
        ('达播锁零货号数', str(len(lock))),
        ('规则-解禁上架', '活动款 且 尺码状态=尺码下线 且 可售库存>0（达播锁零款：尺码下线一律上架）'),
        ('规则-禁售下架', '活动款 且 尺码状态=尺码上线 且 可售库存<=0（达播锁零款除外）'),
    ]

    now2 = datetime.datetime.now()
    date_tag = now2.strftime('%m.%d')
    out_path = os.path.join(out, '解禁禁售%s_AI产出.xlsx' % date_tag)
    info = base_info + [
        ('解禁上架条数', str(len(up))),
        ('禁售下架条数', str(len(dn))),
        ('活动价为零预警条数', str(len(zero))),
        ('备注', '本文件由 AI 生成，仅供参考；解禁上架/禁售下架 分别在两个 sheet'),
    ]
    def _write_book(path):
        with pd.ExcelWriter(path, engine='openpyxl') as w:
            up.to_excel(w, sheet_name='解禁上架', index=False)
            dn.to_excel(w, sheet_name='禁售下架', index=False)
            if len(zero):
                zz = zero[[x for x in ['商品ID', 'P_SKU', '条码', '货号', '唯品价', '到手价', '已绑定档期'] if x in zero.columns]].copy()
                zz['活动价'] = 0
                zz.to_excel(w, sheet_name='活动价为零预警', index=False)
            pd.DataFrame(info, columns=['项目', '内容']).to_excel(w, sheet_name='AI说明', index=False)

    try:
        _write_book(out_path)
    except PermissionError:
        import time as _t
        out_path = os.path.join(out, '解禁禁售%s_AI产出_%s.xlsx' % (date_tag, _t.strftime('%H%M%S')))
        print('目标文件被占用，改写到：' + out_path)
        _write_book(out_path)

    print('合并行数 %d | 活动款行数 %d | 达播锁零货号 %d' % (len(d), int(isact.sum()), len(lock)))
    print('解禁上架 %d 条 / 禁售下架 %d 条 -> %s' % (len(up), len(dn), out_path))
    if len(zero): print('活动价=0 的下架行 %d 条（见同文件 活动价为零预警 sheet）' % len(zero))

if __name__ == '__main__':
    main()
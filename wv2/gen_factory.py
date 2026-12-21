#!/usr/bin/env python3
"""把 wv2/unitconv.factory.json 生成 JS 字面量，注入带 /*FACTORY:BEGIN*/ 标记的 HTML。
用法: python3 gen_factory.py <html> [<html>...]
"""
import json, sys, re, os

def js_val(v):
    # 保留高精度数字（float 用 repr，整数去掉 .0）
    if isinstance(v, bool):
        return 'true' if v else 'false'
    if isinstance(v, (int, float)):
        if isinstance(v, float) and v.is_integer() and abs(v) < 1e15:
            return str(int(v))
        return repr(v)
    if v is None:
        return 'null'
    if isinstance(v, str):
        return "'" + v.replace('\\', '\\\\').replace("'", "\\'") + "'"
    if isinstance(v, list):
        return '[' + ','.join(js_val(x) for x in v) + ']'
    if isinstance(v, dict):
        return '{' + ','.join(js_val(k) + ':' + js_val(x) for k, x in v.items()) + '}'
    raise TypeError(type(v))

def build(path):
    with open(path, encoding='utf-8') as f:
        data = json.load(f)
    cats = []
    for c in data['categories']:
        units = []
        for u in c['units']:
            arr = [u['name'], u['mul']]
            add = u.get('add', 0)
            note = u.get('note', '')
            if note or add:
                arr.append(add)
            if note:
                arr.append(note)
            units.append(arr)
        cats.append('{name:%s,units:[%s]}' % (js_val(c['name']), ','.join(js_val(u) for u in units)))
    return 'var FACTORY = [\n      ' + ',\n      '.join(cats) + '\n    ];'

def main():
    src = os.path.join(os.path.dirname(os.path.abspath(__file__)), 'unitconv.factory.json')
    literal = build(src)
    for path in sys.argv[1:]:
        with open(path, encoding='utf-8') as f:
            text = f.read()
        new, n = re.subn(r'/\*FACTORY:BEGIN\*/.*?/\*FACTORY:END\*/',
                         '/*FACTORY:BEGIN*/\n    ' + literal.replace('\\', '\\\\') + '\n    /*FACTORY:END*/',
                         text, flags=re.S)
        if n != 1:
            print('SKIP (markers=%d): %s' % (n, path))
            continue
        with open(path, 'w', encoding='utf-8') as f:
            f.write(new)
        print('OK:', path)

if __name__ == '__main__':
    main()

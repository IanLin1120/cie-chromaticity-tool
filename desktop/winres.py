"""Write a COFF resource object (rsrc_windows_amd64.syso) with the app icon, a version block and a manifest.

The Go linker picks up *.syso files in the package directory, so `go build` embeds these resources in the exe.
No external tools needed: icons are stored as PNG images (supported by Windows Vista and later).
"""
import io, struct

RT_ICON, RT_GROUP_ICON, RT_VERSION, RT_MANIFEST = 3, 14, 16, 24
LANG = 0x0404   # zh-TW

MANIFEST = b'''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<assembly xmlns="urn:schemas-microsoft-com:asm.v1" manifestVersion="1.0">
  <assemblyIdentity type="win32" name="CIEChromaticityTool" version="1.0.0.0" processorArchitecture="amd64"/>
  <trustInfo xmlns="urn:schemas-microsoft-com:asm.v3"><security><requestedPrivileges>
    <requestedExecutionLevel level="asInvoker" uiAccess="false"/>
  </requestedPrivileges></security></trustInfo>
  <compatibility xmlns="urn:schemas-microsoft-com:compatibility.v1"><application>
    <supportedOS Id="{8e0f7a12-bfb3-4fe8-b9a5-48fd50a15a9a}"/>
  </application></compatibility>
</assembly>
'''

def icon_pngs(src_png, sizes=(16, 24, 32, 48, 64, 128, 256)):
    from PIL import Image
    im = Image.open(src_png).convert('RGBA')
    out = []
    for s in sizes:
        b = io.BytesIO(); im.resize((s, s), Image.LANCZOS).save(b, 'PNG', optimize=True); out.append((s, b.getvalue()))
    return out

def _u16z(s): return s.encode('utf-16-le') + b'\0\0'

def _pad4(b): return b + b'\0' * (-len(b) % 4)

def _vs_node(key, value=b'', children=(), text=False):
    """VS_VERSIONINFO-style node: wLength, wValueLength, wType, szKey, padding, Value, padding, Children."""
    head_key = _pad4(struct.pack('<HHH', 0, 0, 0) + _u16z(key))
    body = _pad4(value) + b''.join(children)
    vlen = len(value) // 2 if text else len(value)
    node = struct.pack('<HHH', len(head_key) + len(body), vlen, 1 if text else 0) + head_key[6:] + body
    return _pad4(node) if children else node

def version_block(version, strings):
    v = [int(x) for x in version.split('.')] + [0] * 4
    ms, ls = (v[0] << 16) | v[1], (v[2] << 16) | v[3]
    fixed = struct.pack('<13I', 0xFEEF04BD, 0x00010000, ms, ls, ms, ls, 0x3F, 0, 0x40004, 1, 0, 0, 0)
    strs = [_pad4(_vs_node(k, _u16z(val), text=True)) for k, val in strings.items()]
    table = _vs_node('%04x04b0' % LANG, children=strs)
    sfi = _vs_node('StringFileInfo', children=[table])
    var = _vs_node('Translation', struct.pack('<HH', LANG, 1200))
    vfi = _vs_node('VarFileInfo', children=[var])
    return _vs_node('VS_VERSION_INFO', fixed, children=[sfi, vfi])

def build_syso(path, icon_png, version, strings):
    pngs = icon_pngs(icon_png)
    res = {RT_ICON: {}, RT_GROUP_ICON: {}, RT_VERSION: {1: version_block(version, strings)}, RT_MANIFEST: {1: MANIFEST}}
    grp = struct.pack('<HHH', 0, 1, len(pngs))
    for i, (s, data) in enumerate(pngs, start=1):
        res[RT_ICON][i] = data
        grp += struct.pack('<BBBBHHIH', s % 256, s % 256, 0, 0, 1, 32, len(data), i)
    res[RT_GROUP_ICON][1] = grp

    # layout: type dir, name dirs, language dirs, data entries, then the data itself
    types = sorted(res)
    dir_size = lambda n: 16 + 8 * n
    off = dir_size(len(types))
    name_off, lang_off = {}, {}
    for t in types:
        name_off[t] = off; off += dir_size(len(res[t]))
    for t in types:
        for n in sorted(res[t]):
            lang_off[(t, n)] = off; off += dir_size(1)
    entry_off = {}
    for t in types:
        for n in sorted(res[t]):
            entry_off[(t, n)] = off; off += 16
    data_off = {}
    for t in types:
        for n in sorted(res[t]):
            off += -off % 8; data_off[(t, n)] = off; off += len(res[t][n])

    raw = bytearray(off); relocs = []
    def put_dir(at, entries):   # entries: list of (id, target, is_dir)
        struct.pack_into('<IIHHHH', raw, at, 0, 0, 0, 0, 0, len(entries))
        for k, (i, tgt, isdir) in enumerate(entries):
            struct.pack_into('<II', raw, at + 16 + 8 * k, i, tgt | (0x80000000 if isdir else 0))
    put_dir(0, [(t, name_off[t], True) for t in types])
    for t in types:
        put_dir(name_off[t], [(n, lang_off[(t, n)], True) for n in sorted(res[t])])
        for n in sorted(res[t]):
            put_dir(lang_off[(t, n)], [(LANG, entry_off[(t, n)], False)])
            struct.pack_into('<IIII', raw, entry_off[(t, n)], data_off[(t, n)], len(res[t][n]), 0, 0)
            relocs.append(entry_off[(t, n)])   # OffsetToData is an RVA: relocated against the section start
            raw[data_off[(t, n)]:data_off[(t, n)] + len(res[t][n])] = res[t][n]

    # COFF object: header, one .rsrc section, raw data, relocations, symbol table (+ empty string table)
    hdr_size, sec_size = 20, 40
    p_raw = hdr_size + sec_size
    p_rel = p_raw + len(raw)
    p_sym = p_rel + 10 * len(relocs)
    coff = struct.pack('<HHIIIHH', 0x8664, 1, 0, p_sym, 1, 0, 0)
    sect = struct.pack('<8sIIIIIIHHI', b'.rsrc', 0, 0, len(raw), p_raw, p_rel, 0, len(relocs), 0, 0x40000040)
    rel = b''.join(struct.pack('<IIH', r, 0, 3) for r in relocs)   # IMAGE_REL_AMD64_ADDR32NB, symbol 0
    sym = struct.pack('<8sIhHBB', b'.rsrc', 0, 1, 0, 3, 0)          # static symbol for section 1
    with open(path, 'wb') as f:
        f.write(coff + sect + bytes(raw) + rel + sym + struct.pack('<I', 4))

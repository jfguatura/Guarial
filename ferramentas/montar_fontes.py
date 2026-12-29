"""Gera as fontes do PDF do Guarial (assets/fontes): TTF estático, só caracteres latinos, sem hinting e RENOMEADO (licença OFL).
Uso (Linux, pip install fonttools brotli; npm i @fontsource/eb-garamond em /tmp/npmx): python3 ferramentas/montar_fontes.py assets/fontes
As fontes de origem vêm dos pacotes fonts-liberation2, fonts-crosextra-carlito/caladea, fonts-dejavu e Google Fonts (Gelasio, Open Sans)."""
import json, os, sys
from fontTools.ttLib import TTFont
from fontTools.varLib import instancer
from fontTools import subset

G = '/usr/share/fonts/truetype'
GF = G + '/google-fonts/ofl'
FS = '/tmp/npmx/node_modules/@fontsource/eb-garamond/files'
ESTILOS = ['normal', 'negrito', 'italico', 'negritoitalico']
# id do Guarial -> (nome da fonte livre, [arquivo por estilo] ou (variável, eixos))
MAPA = {
  'arial':    ('Liberation Sans', [f'{G}/liberation/LiberationSans-{s}.ttf' for s in ['Regular','Bold','Italic','BoldItalic']]),
  'times':    ('Liberation Serif', [f'{G}/liberation/LiberationSerif-{s}.ttf' for s in ['Regular','Bold','Italic','BoldItalic']]),
  'courier':  ('Liberation Mono', [f'{G}/liberation/LiberationMono-{s}.ttf' for s in ['Regular','Bold','Italic','BoldItalic']]),
  'calibri':  ('Carlito', [f'{G}/crosextra/Carlito-{s}.ttf' for s in ['Regular','Bold','Italic','BoldItalic']]),
  'cambria':  ('Caladea', [f'{G}/crosextra/Caladea-{s}.ttf' for s in ['Regular','Bold','Italic','BoldItalic']]),
  'georgia':  ('Gelasio', [(f'{GF}/gelasio/Gelasio[wght].ttf', {'wght':400}), (f'{GF}/gelasio/Gelasio[wght].ttf', {'wght':700}),
                           (f'{GF}/gelasio/Gelasio-Italic[wght].ttf', {'wght':400}), (f'{GF}/gelasio/Gelasio-Italic[wght].ttf', {'wght':700})]),
  'segoe':    ('Open Sans', [(f'{GF}/opensans/OpenSans[wdth,wght].ttf', {'wght':400,'wdth':100}), (f'{GF}/opensans/OpenSans[wdth,wght].ttf', {'wght':700,'wdth':100}),
                             (f'{GF}/opensans/OpenSans-Italic[wdth,wght].ttf', {'wght':400,'wdth':100}), (f'{GF}/opensans/OpenSans-Italic[wdth,wght].ttf', {'wght':700,'wdth':100})]),
  'verdana':  ('DejaVu Sans', [f'{G}/dejavu/DejaVuSans{s}.ttf' for s in ['','-Bold','-Oblique','-BoldOblique']]),
  'tahoma':   ('DejaVu Sans Condensed', [f'{G}/dejavu/DejaVuSansCondensed{s}.ttf' for s in ['','-Bold','-Oblique','-BoldOblique']]),
  'garamond': ('EB Garamond', [f'{FS}/eb-garamond-latin-{s}.woff2' for s in ['400-normal','700-normal','400-italic','700-italic']]),
}
UNICODES = ('U+0020-007E,U+00A0-024F,U+02B0-02FF,U+0300-036F,U+1E00-1EFF,U+2000-206F,U+20A0-20CF,'
            'U+2100-215F,U+2190-21FF,U+2212,U+2215,U+221E,U+2248,U+2260-2265,U+25A0-25CF,U+2610-2612,U+2713,U+2714,U+FB01,U+FB02')
# Nomes novos: a licença OFL não deixa versões modificadas (o recorte) usarem nomes reservados (ex.: "Liberation", "Carlito")
NOVOS = {'arial':'Guarial Sans','times':'Guarial Serif','courier':'Guarial Mono','calibri':'Guarial Sans C','cambria':'Guarial Serif C',
         'georgia':'Guarial Serif G','segoe':'Guarial Humanist','verdana':'Guarial Sans W','tahoma':'Guarial Sans N','garamond':'Guarial Garalde'}
SUB = {'normal':'Regular','negrito':'Bold','italico':'Italic','negritoitalico':'Bold Italic'}
def renomear(f, fid, estilo, original):
    nome = NOVOS[fid]; sub = SUB[estilo]; ps = (nome.replace(' ','') + '-' + sub.replace(' ','')).replace('-Regular','')
    t = f['name']
    for rec in list(t.names):
        if rec.nameID in (1, 2, 3, 4, 6, 16, 17, 21, 22, 25): t.removeNames(nameID=rec.nameID)
    for pid, eid, lid in ((3, 1, 0x409), (1, 0, 0)):
        t.setName(nome, 1, pid, eid, lid); t.setName(sub, 2, pid, eid, lid); t.setName(f'{nome} {sub}'.replace(' Regular',''), 4, pid, eid, lid)
        t.setName(ps, 6, pid, eid, lid); t.setName(f'{ps};Guarial', 3, pid, eid, lid)
        t.setName(f'Recorte (só caracteres latinos) de "{original}", renomeado para uso no Guarial. Créditos e licença: LICENCAS.txt', 10, pid, eid, lid)
saida = sys.argv[1] if len(sys.argv) > 1 else "assets/fontes"
os.makedirs(saida, exist_ok=True)
metricas = {}
total = 0
for fid, (nome, arquivos) in MAPA.items():
    for estilo, origem in zip(ESTILOS, arquivos):
        if isinstance(origem, tuple):
            f = instancer.instantiateVariableFont(TTFont(origem[0]), origem[1])
        else:
            f = TTFont(origem)
        f.flavor = None
        opts = subset.Options(); opts.hinting = False; opts.layout_features = []; opts.name_IDs = ['*']
        opts.notdef_outline = True; opts.drop_tables += ['DSIG', 'GSUB', 'GPOS', 'kern', 'STAT', 'MVAR', 'HVAR', 'fvar', 'gvar', 'avar']
        s = subset.Subsetter(opts); s.populate(unicodes=subset.parse_unicodes(UNICODES)); s.subset(f)
        destino = f'{saida}/{fid}-{estilo}.ttf'
        renomear(f, fid, estilo, nome)
        f.save(destino)
        tam = os.path.getsize(destino); total += tam
        if estilo == 'normal':
            os2, hhea, upm = f['OS/2'], f['hhea'], f['head'].unitsPerEm
            win = (os2.usWinAscent + os2.usWinDescent) / upm
            hh = (hhea.ascent - hhea.descent + hhea.lineGap) / upm
            metricas[fid] = {'livre': nome, 'linha': round(max(win, hh), 4), 'ascendente': round(os2.usWinAscent / upm, 4)}
        print(f'{fid:9} {estilo:15} {tam/1024:7.1f} KB  ({nome})')
json.dump(metricas, open(f'{saida}/metricas.json', 'w'), ensure_ascii=False, indent=1)
print(f'Total {total/1024/1024:.2f} MB'); print(json.dumps(metricas, ensure_ascii=False))

# -*- coding: utf-8 -*-
"""
NEXUS PEPTIDES — atualizador do site
====================================
Lê a planilha produtos.xlsx (abas PRODUTOS e CONFIG) e gera data/catalogo.js,
que o index.html carrega. Nenhum preço fica escrito no código: tudo vem da planilha.

Uso:
    python atualizar_site.py              -> só gera o catálogo
    python atualizar_site.py --publicar   -> gera e envia ao GitHub (git add/commit/push)

Requisito: Python 3.8+ e openpyxl  (pip install openpyxl)
"""
import json
import re
import subprocess
import sys
import unicodedata
from datetime import datetime
from pathlib import Path
from urllib.parse import quote

try:
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    sys.stderr.reconfigure(encoding="utf-8", errors="replace")
except Exception:
    pass

BASE_DIR = Path(__file__).parent.resolve()
IMG_DIR = BASE_DIR / "imagens_produtos"
COA_DIR = BASE_DIR / "certificados"
OUT_JS = BASE_DIR / "data" / "catalogo.js"
REPORT = BASE_DIR / "relatorio_atualizacao.txt"
IMG_EXTS = (".webp", ".png", ".jpg", ".jpeg", ".avif")
IMG_OUT_DIR = BASE_DIR / "assets" / "img" / "produtos"   # fotos otimizadas usadas pelo site
IMG_MAX_PX = 900          # lado maior da foto publicada
IMG_MAX_SOURCE_MB = 25    # ignora arquivos absurdamente grandes
IMG_MAX_PIXELS = 40_000_000

COL_ALIASES = {
    "produto":   ["produto", "nome", "peptideo", "item"],
    "volume":    ["volume", "tamanho", "qtd", "quantidade"],
    "medida":    ["medida", "unidade", "un"],
    "estoque":   ["estoque", "disponibilidade", "status", "disponivel"],
    "preco":     ["preco (usd)", "preco usd", "preco", "valor", "price"],
    "promocao":  ["promocao (%)", "promocao", "promo", "desconto"],
    "categoria": ["categoria", "category"],
    "destaque":  ["destaque", "featured"],
    "coa":       ["coa", "certificado", "laudo"],
    "descricao": ["descricao", "description", "info"],
}

STATUS_MAP = [  # ordem importa: "INDISPONIVEL" antes de "DISPONIVEL"
    (("INDISPONIVEL", "ESGOTADO", "SEM ESTOQUE", "SOLD OUT", "OUT OF STOCK", "NAO", "FALTA"), "soldout"),
    (("EM BREVE", "COMING SOON", "AGUARDANDO", "EM ESPERA", "BREVE"), "soon"),
    (("DISPONIVEL", "AVAILABLE", "EM ESTOQUE", "SIM", "ATIVO"), "available"),
]

CONFIG_DEFAULTS = {
    "WHATSAPP": "12145320952",
    "TELEFONE": "+1 214 532-0952",
    "EMAIL": "",
    "INSTAGRAM": "",
    "SMS": "",
    "TELEGRAM": "",
    "FAIXA_AVISO": "The Nexus Collection | Research-grade peptides | Prices in USD",
    "HERO_TITULO": "Delicate science, precisely made.",
    "HERO_TEXTO": "A curated collection of research peptides for laboratories and research professionals.",
}

avisos = []


def aviso(msg):
    avisos.append(msg)
    print("  [AVISO] " + msg)


def sem_acento(v):
    return unicodedata.normalize("NFKD", str(v or "")).encode("ascii", "ignore").decode()


def norm_header(v):
    return " ".join(sem_acento(v).strip().lower().split())


def norm_nome(v):
    s = sem_acento(v).upper()
    for ch in "-+/,.()%":
        s = s.replace(ch, " ")
    return " ".join(s.split())


def slugify(v):
    s = re.sub(r"[^a-z0-9]+", "-", sem_acento(v).lower()).strip("-")
    return s or "item"


def parse_preco(v):
    if v is None or v == "":
        return None
    if isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        return float(v)
    s = re.sub(r"[^0-9.,\-]", "", str(v))  # remove US$, R$, USD, espaços...
    if "," in s and "." in s:          # 1,234.56  ou  1.234,56
        s = s.replace(",", "") if s.rfind(".") > s.rfind(",") else s.replace(".", "").replace(",", ".")
    elif "," in s:
        s = s.replace(",", ".")
    try:
        return float(s)
    except ValueError:
        return None


def parse_promo(v):
    if v is None or v == "":
        return 0.0
    if isinstance(v, (int, float)) and not isinstance(v, bool):
        p = float(v)
    else:
        s = str(v).replace("%", "").replace(",", ".").strip()
        if not s:
            return 0.0
        try:
            p = float(s)
        except ValueError:
            return None
    if p > 1:
        p /= 100.0
    if p < 0 or p > 0.95:
        return None
    return p


def parse_status(v):
    if v is None or str(v).strip() == "":
        return None
    if isinstance(v, bool):
        return "available" if v else "soldout"
    s = norm_nome(v)
    for chaves, st in STATUS_MAP:
        if any(k in s for k in chaves):
            return st
    return None


def parse_sim(v):
    return norm_nome(v) in ("SIM", "S", "YES", "Y", "X", "TRUE", "1")


def fmt_volume(v):
    if v is None or str(v).strip() == "":
        return ""
    if isinstance(v, float) and v.is_integer():
        return str(int(v))
    if isinstance(v, (int, float)):
        return str(v)
    return str(v).strip()


def achar_planilha():
    preferida = BASE_DIR / "produtos.xlsx"
    if preferida.exists():
        return preferida
    cands = [f for f in BASE_DIR.glob("*.xlsx") if not f.name.startswith("~$")]
    if not cands:
        raise FileNotFoundError("Nenhuma planilha .xlsx encontrada na pasta do site.")
    return max(cands, key=lambda f: f.stat().st_mtime)


def aba_produtos(wb):
    for ws in wb.worksheets:
        if norm_header(ws.title) == "produtos":
            return ws
    return wb.active


def ler_config(wb):
    cfg = dict(CONFIG_DEFAULTS)
    ws = next((w for w in wb.worksheets if norm_header(w.title) == "config"), None)
    if ws is None:
        aviso("Aba CONFIG não encontrada — usando valores padrão.")
        return cfg
    for row in ws.iter_rows(min_row=1, values_only=True):
        if not row or row[0] is None:
            continue
        chave = norm_nome(row[0]).replace(" ", "_")
        if chave in cfg:
            val = row[1] if len(row) > 1 else None
            if isinstance(val, float) and val.is_integer():
                val = int(val)
            cfg[chave] = "" if val is None else str(val).strip()
    cfg["WHATSAPP"] = re.sub(r"\D", "", cfg["WHATSAPP"])
    if not cfg["WHATSAPP"]:
        aviso("WHATSAPP vazio na aba CONFIG — o botão de pedido não vai funcionar.")
    cfg["INSTAGRAM"] = cfg["INSTAGRAM"].lstrip("@")
    # SMS: número com código do país; vazio = usa o TELEFONE
    sms = re.sub(r"[^\d]", "", cfg["SMS"] or cfg["TELEFONE"])
    cfg["SMS"] = ("+" + sms) if sms else ""
    # TELEGRAM: usuário (sem @), link t.me/... ou número
    tg = cfg["TELEGRAM"].strip()
    tg = re.sub(r"^(https?://)?(www\.)?(t\.me|telegram\.me)/", "", tg, flags=re.I).lstrip("@").strip("/")
    if not tg:
        tg = "+" + cfg["WHATSAPP"] if cfg["WHATSAPP"] else ""
        aviso("TELEGRAM vazio na aba CONFIG — o botão usa o número do WhatsApp (t.me/+número). "
              "Prefira preencher o usuário do Telegram.")
    elif re.fullmatch(r"\+?[\d\s()\-]{8,}", tg):
        tg = "+" + re.sub(r"\D", "", tg)
    elif not re.fullmatch(r"[A-Za-z][A-Za-z0-9_]{3,31}", tg):
        aviso(f"TELEGRAM '{cfg['TELEGRAM']}' não parece um usuário válido — botão do Telegram desativado.")
        tg = ""
    cfg["TELEGRAM"] = tg
    return cfg


def ler_produtos(ws):
    header_row, idx = None, {}
    for r in range(1, min(ws.max_row, 15) + 1):
        vals = [norm_header(c.value) for c in ws[r]]
        mapa = {}
        for key, aliases in COL_ALIASES.items():
            for i, h in enumerate(vals):
                if h and (h in aliases or any(h.startswith(a) for a in aliases)):
                    if i not in mapa.values():
                        mapa[key] = i
                        break
        if "produto" in mapa and "preco" in mapa:
            header_row, idx = r, mapa
            break
    if header_row is None:
        raise ValueError("Cabeçalho não reconhecido: a aba PRODUTOS precisa das colunas PRODUTO e PREÇO (USD).")

    def cell(row, key):
        i = idx.get(key)
        return row[i] if i is not None and i < len(row) else None

    linhas = []
    for n, row in enumerate(ws.iter_rows(min_row=header_row + 1, values_only=True), header_row + 1):
        nome_raw = cell(row, "produto")
        if nome_raw is None or not str(nome_raw).strip():
            continue
        nome_raw = " ".join(str(nome_raw).split())
        volume = fmt_volume(cell(row, "volume"))
        medida = str(cell(row, "medida") or "").strip().upper()

        nome = nome_raw
        if volume:  # "BPC-157 5 MG" na coluna PRODUTO -> remove a repetição do tamanho
            nome = re.sub(r"\s+" + re.escape(volume) + r"\s*" + re.escape(medida) + r"$", "", nome, flags=re.I).strip() or nome_raw
        elif medida:
            nome = re.sub(r"\s+" + re.escape(medida) + r"$", "", nome, flags=re.I).strip() or nome_raw
        if not volume and not medida:
            m = re.search(r"\s+(\d+(?:[.,]\d+)?)\s*(MG|ML|MCG|G|UI|IU)$", nome, flags=re.I)
            if m:
                volume, medida, nome = m.group(1), m.group(2).upper(), nome[: m.start()].strip()

        size = f"{volume} {medida}".strip() if volume else medida.title()

        preco = parse_preco(cell(row, "preco"))
        if preco is None or preco <= 0:
            aviso(f"Linha {n}: '{nome_raw}' sem preço válido ({cell(row, 'preco')!r}) — NÃO publicada.")
            continue
        promo = parse_promo(cell(row, "promocao"))
        if promo is None:
            aviso(f"Linha {n}: '{nome_raw}' promoção inválida ({cell(row, 'promocao')!r}) — publicada sem promoção.")
            promo = 0.0
        st_raw = cell(row, "estoque")
        status = parse_status(st_raw)
        if status is None:
            aviso(f"Linha {n}: '{nome_raw}' ESTOQUE '{st_raw}' não reconhecido — publicado como Sold out.")
            status = "soldout"

        linhas.append({
            "linha": n, "nome": nome, "size": size, "preco": round(preco, 2), "promo": promo,
            "status": status,
            "categoria": str(cell(row, "categoria") or "").strip() or "Research Compounds",
            "destaque": parse_sim(cell(row, "destaque")),
            "coa": str(cell(row, "coa") or "").strip(),
            "descricao": " ".join(str(cell(row, "descricao") or "").split()),
        })
    return linhas


def chave_imagem(texto):
    """'AHK-Cu 50 MG', 'ahk-cu-50mg' e 'AHK CU 50MG' viram a mesma chave."""
    return re.sub(r"[^A-Z0-9]", "", norm_nome(texto))


def mapa_imagens():
    """Fotos originais em imagens_produtos/. Cópias como 'nome 1.png' ou 'nome (2).png'
    também são reconhecidas. Em nomes repetidos, PNG/WEBP têm preferência sobre JPEG."""
    if not IMG_DIR.exists():
        return {}
    pref = {".png": 0, ".webp": 1, ".avif": 2, ".jpg": 3, ".jpeg": 3}
    mapa = {}
    for f in sorted(IMG_DIR.iterdir()):
        if not f.is_file() or f.suffix.lower() not in IMG_EXTS:
            continue
        stem = re.sub(r"\s*\(?\d{1,2}\)?$", "", f.stem) if re.search(r"\s\(?\d{1,2}\)?$", f.stem) else f.stem
        for k in {chave_imagem(f.stem), chave_imagem(stem)}:
            atual = mapa.get(k)
            if atual is None or pref[f.suffix.lower()] < pref[atual.suffix.lower()]:
                mapa[k] = f
    return mapa


_pillow = None
IMGS_USADAS = set()


def pillow():
    global _pillow
    if _pillow is None:
        try:
            from PIL import Image
            Image.MAX_IMAGE_PIXELS = IMG_MAX_PIXELS
            _pillow = Image
        except ImportError:
            _pillow = False
            aviso("Pillow não instalado — fotos publicadas sem otimização (rode: pip install pillow).")
    return _pillow


def otimizar(origem, slug):
    """Reabre a foto e grava uma cópia nova em WEBP: menor, sem metadados e sem
    nenhum conteúdo extra que estivesse escondido no arquivo original."""
    IMG_OUT_DIR.mkdir(parents=True, exist_ok=True)
    destino = IMG_OUT_DIR / f"{slug}.webp"
    if destino.exists() and destino.stat().st_mtime >= origem.stat().st_mtime:
        return destino
    if origem.stat().st_size > IMG_MAX_SOURCE_MB * 1024 * 1024:
        aviso(f"Imagem '{origem.name}' tem mais de {IMG_MAX_SOURCE_MB} MB — ignorada.")
        return None
    Image = pillow()
    if not Image:
        return None
    try:
        with Image.open(origem) as im:
            im.verify()                     # arquivo de imagem válido?
        with Image.open(origem) as im:
            im.load()
            im = im.convert("RGBA") if im.mode in ("RGBA", "LA", "P") else im.convert("RGB")
            im.thumbnail((IMG_MAX_PX, IMG_MAX_PX), Image.LANCZOS)
            tmp = destino.with_suffix(".tmp")
            im.save(tmp, "WEBP", quality=84, method=6)
            tmp.replace(destino)
        return destino
    except Exception as e:
        aviso(f"Imagem '{origem.name}' inválida ou corrompida ({type(e).__name__}) — ignorada.")
        return None


def achar_imagem(imgs, nome, size):
    slug = slugify(f"{nome} {size}")
    origem = imgs.get(chave_imagem(f"{nome} {size}")) or imgs.get(chave_imagem(nome))
    if origem:
        IMGS_USADAS.add(origem)
        if pillow():
            out = otimizar(origem, slug)
            if out:
                return "assets/img/produtos/" + out.name
        else:
            return "imagens_produtos/" + quote(origem.name)
    pronta = IMG_OUT_DIR / f"{slug}.webp"   # já otimizada antes (originais podem ficar só no seu PC)
    if pronta.exists():
        return "assets/img/produtos/" + pronta.name
    return ""


def resolver_coa(valor, nome):
    if not valor:
        return ""
    if re.match(r"^https?://", valor, re.I):
        return valor
    f = COA_DIR / valor
    if not f.exists():
        aviso(f"COA '{valor}' de '{nome}' não existe em certificados/ — link não publicado.")
        return ""
    return "certificados/" + quote(valor)


def montar_catalogo(linhas):
    imgs = mapa_imagens()
    grupos, ordem = {}, []
    vistos = set()
    for ln in linhas:
        chave = norm_nome(ln["nome"])
        k2 = (chave, norm_nome(ln["size"]))
        if k2 in vistos:
            aviso(f"Linha {ln['linha']}: '{ln['nome']} {ln['size']}' repetido — mantida só a primeira ocorrência.")
            continue
        vistos.add(k2)
        if chave not in grupos:
            grupos[chave] = {
                "id": slugify(ln["nome"]), "name": ln["nome"], "category": ln["categoria"],
                "description": ln["descricao"], "featured": False, "variants": [],
            }
            ordem.append(chave)
        g = grupos[chave]
        if not g["description"] and ln["descricao"]:
            g["description"] = ln["descricao"]
        g["featured"] = g["featured"] or ln["destaque"]
        final = round(ln["preco"] * (1 - ln["promo"]), 2)
        g["variants"].append({
            "size": ln["size"], "price": final, "priceOriginal": ln["preco"],
            "promoPct": round(ln["promo"] * 100, 2), "status": ln["status"],
            "img": achar_imagem(imgs, ln["nome"], ln["size"]),
            "coa": resolver_coa(ln["coa"], ln["nome"]),
        })
    sobrando = sorted({f.name for f in imgs.values()} - {f.name for f in IMGS_USADAS})
    if sobrando:
        print("  [INFO] Fotos sem produto correspondente (não usadas): " + ", ".join(sobrando))
    usados = set()
    produtos = []
    for chave in ordem:
        g = grupos[chave]
        base, i = g["id"], 2
        while g["id"] in usados:
            g["id"] = f"{base}-{i}"; i += 1
        usados.add(g["id"])
        produtos.append(g)
    return produtos


def escrever_js(cfg, produtos):
    OUT_JS.parent.mkdir(parents=True, exist_ok=True)
    gerado = datetime.now().strftime("%Y-%m-%d %H:%M")
    config = {
        "whatsapp": cfg["WHATSAPP"], "phone": cfg["TELEFONE"], "email": cfg["EMAIL"],
        "instagram": cfg["INSTAGRAM"], "sms": cfg["SMS"], "telegram": cfg["TELEGRAM"],
        "announcements": [p.strip() for p in cfg["FAIXA_AVISO"].split("|") if p.strip()],
        "heroTitle": cfg["HERO_TITULO"], "heroText": cfg["HERO_TEXTO"],
        "updatedAt": gerado,
    }
    dump = lambda o: json.dumps(o, ensure_ascii=False, indent=1).replace("</", "<\\/")
    js = ("/* ARQUIVO GERADO AUTOMATICAMENTE por atualizar_site.py — não edite à mão.\n"
          "   Edite produtos.xlsx e rode o atualizador novamente. */\n"
          f"window.NEXUS_CONFIG = {dump(config)};\n"
          f"window.NEXUS_PRODUCTS = {dump(produtos)};\n")
    OUT_JS.write_text(js, encoding="utf-8")
    return gerado


def conferencia(produtos):
    rot = {"available": "DISPONIVEL", "soon": "EM BREVE", "soldout": "ESGOTADO"}
    linhas = ["=" * 92, "CONFERÊNCIA — todos os valores abaixo vieram da planilha", "=" * 92,
              f"{'PRODUTO':<36}{'TAMANHO':<11}{'PREÇO':>10}{'PROMO':>8}{'FINAL':>10}  {'ESTOQUE':<11}"]
    for p in produtos:
        for v in p["variants"]:
            linhas.append(f"{p['name'][:35]:<36}{v['size'][:10]:<11}{v['priceOriginal']:>10.2f}"
                          f"{v['promoPct']:>7.0f}%{v['price']:>10.2f}  {rot[v['status']]:<11}")
    nvar = sum(len(p["variants"]) for p in produtos)
    ndisp = sum(1 for p in produtos for v in p["variants"] if v["status"] == "available")
    linhas += ["=" * 92, f"{len(produtos)} produtos | {nvar} variações | {ndisp} disponíveis | "
               f"{sum(1 for p in produtos if p['featured'])} em destaque"]
    return linhas


def publicar():
    if not (BASE_DIR / ".git").exists():
        print("\n[ERRO] Esta pasta não é um repositório git. Veja o README (seção Publicar no GitHub).")
        return False
    msg = "Atualiza catálogo " + datetime.now().strftime("%Y-%m-%d %H:%M")
    for cmd in (["git", "add", "-A"], ["git", "commit", "-m", msg], ["git", "push"]):
        r = subprocess.run(cmd, cwd=BASE_DIR, capture_output=True, text=True, encoding="utf-8", errors="replace")
        out = (r.stdout + r.stderr).strip()
        if out:
            print(out)
        if r.returncode != 0:
            if cmd[1] == "commit" and "nothing to commit" in out:
                print("Nada mudou desde a última publicação.")
                return True
            print(f"\n[ERRO] Falhou: {' '.join(cmd)}")
            return False
    print("\nPublicado! O GitHub Pages atualiza em 1-2 minutos.")
    return True


def main():
    try:
        import openpyxl
    except ImportError:
        print("[ERRO] Falta o pacote openpyxl. Rode:  pip install openpyxl")
        return 1
    try:
        xlsx = achar_planilha()
        print(f"Planilha: {xlsx.name}")
        wb = openpyxl.load_workbook(xlsx, data_only=True)
    except PermissionError:
        print("[ERRO] A planilha está aberta/travada. Feche o Excel e tente de novo.")
        return 1
    except Exception as e:
        print(f"[ERRO] Não consegui abrir a planilha: {e}")
        return 1

    try:
        cfg = ler_config(wb)
        linhas = ler_produtos(aba_produtos(wb))
    except Exception as e:
        print(f"[ERRO] {e}")
        return 1
    if not linhas:
        print("[ERRO] Nenhum produto válido na planilha — o site NÃO foi alterado.")
        return 1

    produtos = montar_catalogo(linhas)
    gerado = escrever_js(cfg, produtos)
    rel = conferencia(produtos)
    print("\n" + "\n".join(rel))
    if avisos:
        print(f"\n{len(avisos)} aviso(s) — confira acima.")
    REPORT.write_text(f"Atualização: {gerado}\n\n" + "\n".join(rel) +
                      ("\n\nAVISOS:\n" + "\n".join(avisos) if avisos else "\n\nSem avisos.") + "\n",
                      encoding="utf-8")
    print(f"\nOK — catálogo gerado em data/catalogo.js ({gerado}).")

    if "--publicar" in sys.argv:
        return 0 if publicar() else 1
    return 0


if __name__ == "__main__":
    sys.exit(main())

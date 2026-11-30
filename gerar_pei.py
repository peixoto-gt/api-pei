"""
gerar_pei.py — monta o modelo de Plano Educacional Individualizado (PEI) em .docx.

Só os DADOS DO ALUNO são preenchidos (identificação). Todo o restante é espaço em
branco para a equipe pedagógica preencher no Word. Nada é guardado: a função recebe
os dados, devolve os bytes do arquivo e termina.
"""
import datetime
import io
import re
import unicodedata

from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor

AZUL = RGBColor(0x1B, 0x3A, 0x6B)
CINZA = RGBColor(0x56, 0x5B, 0x63)
FUNDO_CABECALHO = 'EAF0FA'
FUNDO_ROTULO = 'F3F2EC'
FUNDO_AVISO = 'FFF3D3'
LARGURA_UTIL_CM = 17.0  # A4 (21 cm) com margens de 2 cm

LIMITES = {'nome': 160, 'turma': 60, 'necessidade_principal': 160, 'observacoes': 3000, 'escola': 160}


class ErroDeValidacao(Exception):
    """Dados recebidos inválidos; .erros é uma lista de mensagens em português."""

    def __init__(self, erros):
        super().__init__('; '.join(erros))
        self.erros = erros


# --------------------------------------------------------------------------- entrada
def _texto(valor, maximo):
    """Texto seguro para o Word: só caracteres válidos em XML 1.0, sem controles, limitado."""
    if valor is None:
        return ''
    if not isinstance(valor, str):
        valor = str(valor)
    valor = unicodedata.normalize('NFC', valor).replace('\r\n', '\n').replace('\r', '\n')
    valor = ''.join(
        c for c in valor
        if c in '\n\t' or (ord(c) >= 32 and ord(c) != 0x7F and not (0xD800 <= ord(c) <= 0xDFFF) and ord(c) not in (0xFFFE, 0xFFFF))
    )
    return valor.strip()[:maximo]


def _data(valor):
    """Aceita AAAA-MM-DD ou DD/MM/AAAA; devolve datetime.date ou None."""
    if not valor:
        return None
    valor = str(valor).strip()
    for formato in ('%Y-%m-%d', '%d/%m/%Y'):
        try:
            return datetime.datetime.strptime(valor, formato).date()
        except ValueError:
            continue
    raise ValueError('data inválida')


def _idade(nascimento, hoje):
    return hoje.year - nascimento.year - ((hoje.month, hoje.day) < (nascimento.month, nascimento.day))


def validar_dados(dados, hoje=None):
    """Valida e normaliza o corpo recebido. Devolve dict limpo ou levanta ErroDeValidacao."""
    hoje = hoje or datetime.date.today()
    erros = []
    if not isinstance(dados, dict):
        raise ErroDeValidacao(['O corpo da requisição deve ser um objeto JSON.'])

    aluno = dados.get('aluno')
    if not isinstance(aluno, dict):
        raise ErroDeValidacao(['O campo "aluno" é obrigatório e deve ser um objeto.'])

    nome = _texto(aluno.get('nome'), LIMITES['nome'])
    if len(nome) < 2:
        erros.append('O nome do aluno é obrigatório.')

    nascimento = None
    try:
        nascimento = _data(aluno.get('data_nascimento'))
    except ValueError:
        erros.append('A data de nascimento deve estar no formato AAAA-MM-DD ou DD/MM/AAAA.')
    if nascimento and (nascimento > hoje or nascimento.year < 1950):
        erros.append('A data de nascimento é inválida.')
        nascimento = None

    escola = dados.get('escola')
    escola_nome = _texto(escola.get('nome'), LIMITES['escola']) if isinstance(escola, dict) else ''

    ano = dados.get('ano_letivo', hoje.year)
    try:
        ano = int(ano)
    except (TypeError, ValueError):
        erros.append('O ano letivo deve ser um número.')
        ano = hoje.year
    if not 2000 <= ano <= 2100:
        erros.append('O ano letivo deve estar entre 2000 e 2100.')

    if erros:
        raise ErroDeValidacao(erros)

    return {
        'nome': nome,
        'nascimento': nascimento,
        'idade': _idade(nascimento, hoje) if nascimento else None,
        'turma': _texto(aluno.get('turma'), LIMITES['turma']),
        'necessidade': _texto(aluno.get('necessidade_principal'), LIMITES['necessidade_principal']),
        'observacoes': _texto(aluno.get('observacoes'), LIMITES['observacoes']),
        'escola': escola_nome,
        'ano': ano,
        'hoje': hoje,
    }


def nome_do_arquivo(d):
    """Nome de arquivo ASCII e seguro: PEI_Nome_Sobrenome_2026.docx."""
    base = unicodedata.normalize('NFKD', d['nome']).encode('ascii', 'ignore').decode('ascii')
    base = re.sub(r'[^A-Za-z0-9]+', '_', base).strip('_')[:60] or 'aluno'
    return 'PEI_%s_%d.docx' % (base, d['ano'])


# --------------------------------------------------------------------------- utilidades de formatação
def _sombrear(celula, cor):
    tc_pr = celula._tc.get_or_add_tcPr()
    shd = OxmlElement('w:shd')
    shd.set(qn('w:val'), 'clear')
    shd.set(qn('w:color'), 'auto')
    shd.set(qn('w:fill'), cor)
    tc_pr.append(shd)


def _altura_minima(linha, cm):
    tr_pr = linha._tr.get_or_add_trPr()
    altura = OxmlElement('w:trHeight')
    altura.set(qn('w:val'), str(int(cm * 567)))
    altura.set(qn('w:hRule'), 'atLeast')
    tr_pr.append(altura)


def _nao_dividir(linha):
    linha._tr.get_or_add_trPr().append(OxmlElement('w:cantSplit'))


def _repetir_cabecalho(linha):
    linha._tr.get_or_add_trPr().append(OxmlElement('w:tblHeader'))


def _larguras(tabela, larguras_cm):
    tabela.autofit = False
    tabela.alignment = WD_TABLE_ALIGNMENT.CENTER
    for linha in tabela.rows:
        for celula, largura in zip(linha.cells, larguras_cm):
            celula.width = Cm(largura)


def _escrever(celula, texto, negrito=False, tamanho=None, cor=None, italico=False):
    celula.text = ''
    paragrafo = celula.paragraphs[0]
    linhas = texto.split('\n') if texto else ['']
    for i, linha in enumerate(linhas):
        if i > 0:
            paragrafo = celula.add_paragraph()
        corrida = paragrafo.add_run(linha)
        corrida.bold = negrito
        corrida.italic = italico
        if tamanho:
            corrida.font.size = Pt(tamanho)
        if cor is not None:
            corrida.font.color.rgb = cor
        paragrafo.paragraph_format.space_after = Pt(2)
    return celula


def _campo(paragrafo, instrucao):
    """Insere um campo do Word (PAGE, NUMPAGES) que o próprio Word atualiza."""
    for tipo, texto in (('begin', None), (None, instrucao), ('separate', None), (None, '1'), ('end', None)):
        corrida = paragrafo.add_run()
        if tipo:
            f = OxmlElement('w:fldChar')
            f.set(qn('w:fldCharType'), tipo)
            corrida._r.append(f)
        elif texto == instrucao:
            t = OxmlElement('w:instrText')
            t.set(qn('xml:space'), 'preserve')
            t.text = ' %s ' % instrucao
            corrida._r.append(t)
        else:
            corrida.text = texto
        corrida.font.size = Pt(9)
        corrida.font.color.rgb = CINZA


def _titulo(doc, texto, nivel=1):
    paragrafo = doc.add_heading(texto, level=nivel)
    paragrafo.paragraph_format.keep_with_next = True
    return paragrafo


def _paragrafo(doc, texto, tamanho=10.5, cor=None, italico=False, depois=6):
    p = doc.add_paragraph()
    r = p.add_run(texto)
    r.font.size = Pt(tamanho)
    r.italic = italico
    if cor is not None:
        r.font.color.rgb = cor
    p.paragraph_format.space_after = Pt(depois)
    return p


def _tabela(doc, linhas, colunas):
    t = doc.add_table(rows=linhas, cols=colunas)
    t.style = 'Table Grid'
    return t


def _caixa(doc, titulo, altura_cm, texto_previo=''):
    """Título + uma caixa em branco (ou com texto prévio) para preenchimento."""
    _titulo(doc, titulo, 2)
    t = _tabela(doc, 1, 1)
    _larguras(t, [LARGURA_UTIL_CM])
    _altura_minima(t.rows[0], altura_cm)
    _escrever(t.rows[0].cells[0], texto_previo)
    doc.add_paragraph().paragraph_format.space_after = Pt(2)


# --------------------------------------------------------------------------- documento
def gerar_pei_docx(dados):
    """Recebe os dados já validados (validar_dados) e devolve os bytes do .docx."""
    d = dados
    doc = Document()

    secao = doc.sections[0]
    secao.page_width, secao.page_height = Cm(21), Cm(29.7)
    secao.left_margin = secao.right_margin = secao.top_margin = secao.bottom_margin = Cm(2)

    normal = doc.styles['Normal']
    normal.font.name = 'Calibri'
    normal.font.size = Pt(11)
    normal.element.rPr.rFonts.set(qn('w:eastAsia'), 'Calibri')
    padroes = doc.styles.element.find(qn('w:docDefaults'))
    if padroes is not None:
        rpr = padroes.find(qn('w:rPrDefault')).find(qn('w:rPr'))
        idioma = OxmlElement('w:lang')
        idioma.set(qn('w:val'), 'pt-BR')
        idioma.set(qn('w:eastAsia'), 'pt-BR')
        rpr.append(idioma)
    for nome, tam in (('Title', 22), ('Heading 1', 14), ('Heading 2', 12)):
        estilo = doc.styles[nome]
        estilo.font.name = 'Calibri'
        estilo.font.size = Pt(tam)
        estilo.font.bold = True
        estilo.font.color.rgb = AZUL
        estilo.paragraph_format.space_before = Pt(14 if nome != 'Title' else 0)
        estilo.paragraph_format.space_after = Pt(6)

    propriedades = doc.core_properties
    propriedades.title = 'Plano Educacional Individualizado (PEI) — %s' % d['nome']
    propriedades.subject = 'PEI %d' % d['ano']
    propriedades.author = 'Acolia'
    propriedades.language = 'pt-BR'
    propriedades.keywords = 'PEI; AEE; educação inclusiva'

    cab = secao.header.paragraphs[0]
    rc = cab.add_run('Acolia · Plano Educacional Individualizado')
    rc.font.size = Pt(9)
    rc.font.color.rgb = CINZA
    rod = secao.footer.paragraphs[0]
    rod.alignment = WD_ALIGN_PARAGRAPH.CENTER
    rr = rod.add_run('Modelo gerado pela Acolia em %s · Página ' % d['hoje'].strftime('%d/%m/%Y'))
    rr.font.size = Pt(9)
    rr.font.color.rgb = CINZA
    _campo(rod, 'PAGE')
    r2 = rod.add_run(' de ')
    r2.font.size = Pt(9)
    r2.font.color.rgb = CINZA
    _campo(rod, 'NUMPAGES')

    doc.add_paragraph('Plano Educacional Individualizado (PEI)', style='Title')
    subtitulo = 'Ano letivo %d' % d['ano'] + (' · %s' % d['escola'] if d['escola'] else '')
    _paragrafo(doc, subtitulo, tamanho=12, cor=CINZA, depois=10)

    aviso = _tabela(doc, 1, 1)
    _larguras(aviso, [LARGURA_UTIL_CM])
    _sombrear(aviso.rows[0].cells[0], FUNDO_AVISO)
    _escrever(aviso.rows[0].cells[0],
              'Como usar: os dados de identificação abaixo foram preenchidos a partir do cadastro do aluno na Acolia. '
              'Os demais campos estão em branco para a equipe preencher e revisar antes de assinar. '
              'Este documento contém dados pessoais de criança ou adolescente: guarde em local seguro e compartilhe apenas com quem precisa.',
              tamanho=10)
    doc.add_paragraph().paragraph_format.space_after = Pt(2)

    # 1. Identificação (único bloco preenchido)
    _titulo(doc, '1. Identificação do estudante', 1)
    campos = [
        ('Nome completo', d['nome']),
        ('Data de nascimento', d['nascimento'].strftime('%d/%m/%Y') if d['nascimento'] else ''),
        ('Idade', ('%d anos' % d['idade']) if d['idade'] is not None else ''),
        ('Turma / ano', d['turma']),
        ('Escola', d['escola']),
        ('Ano letivo', str(d['ano'])),
        ('Necessidade educacional principal', d['necessidade']),
    ]
    t = _tabela(doc, len(campos), 2)
    _larguras(t, [5.5, 11.5])
    for linha, (rotulo, valor) in zip(t.rows, campos):
        _sombrear(linha.cells[0], FUNDO_ROTULO)
        _escrever(linha.cells[0], rotulo, negrito=True)
        _escrever(linha.cells[1], valor)
        _nao_dividir(linha)
        _altura_minima(linha, 0.9)

    # 2. Equipe
    _titulo(doc, '2. Equipe e responsáveis', 1)
    funcoes = ['Professor(a) do AEE', 'Professor(a) da sala regular', 'Coordenação pedagógica', 'Família / responsável legal', 'Outros profissionais (clínica, terapias)']
    t = _tabela(doc, len(funcoes) + 1, 3)
    _larguras(t, [5.5, 6.5, 5.0])
    for celula, texto in zip(t.rows[0].cells, ('Função', 'Nome', 'Contato')):
        _sombrear(celula, FUNDO_CABECALHO)
        _escrever(celula, texto, negrito=True)
    _repetir_cabecalho(t.rows[0])
    for linha, funcao in zip(t.rows[1:], funcoes):
        _escrever(linha.cells[0], funcao)
        _altura_minima(linha, 1.0)
        _nao_dividir(linha)

    # 3. Informações iniciais
    _titulo(doc, '3. Informações iniciais', 1)
    _caixa(doc, 'Observações do cadastro', 2.5, d['observacoes'])
    _caixa(doc, 'Histórico escolar e de saúde relevante (laudos, avaliações, atendimentos)', 3.5)
    _caixa(doc, 'Potencialidades, interesses e formas de comunicação', 3.5)
    _caixa(doc, 'Barreiras à aprendizagem e à participação', 3.5)

    # 4. Metas
    _titulo(doc, '4. Metas e estratégias', 1)
    _paragrafo(doc, 'Descreva objetivos observáveis e mensuráveis, as estratégias e os recursos, quem é responsável e o prazo.', tamanho=10, cor=CINZA, italico=True)
    t = _tabela(doc, 7, 5)
    _larguras(t, [4.2, 5.4, 2.6, 2.0, 2.8])
    for celula, texto in zip(t.rows[0].cells, ('Objetivo / meta', 'Estratégias e recursos', 'Responsável', 'Prazo', 'Situação')):
        _sombrear(celula, FUNDO_CABECALHO)
        _escrever(celula, texto, negrito=True)
    _repetir_cabecalho(t.rows[0])
    for linha in t.rows[1:]:
        _altura_minima(linha, 2.4)
        _nao_dividir(linha)
        _escrever(linha.cells[4], '☐ Não iniciada\n☐ Em andamento\n☐ Alcançada', tamanho=8.5)

    # 5. Adaptações
    _titulo(doc, '5. Adaptações e recursos de acessibilidade', 1)
    grupos = [
        ('Currículo', ['Objetivos adaptados', 'Conteúdos priorizados', 'Atividades com menos etapas']),
        ('Avaliação', ['Tempo adicional', 'Leitura por mediador', 'Resposta oral', 'Instrumentos diversificados']),
        ('Ambiente e rotina', ['Lugar estratégico em sala', 'Redução de estímulos', 'Rotina com apoio visual']),
        ('Comunicação', ['Comunicação alternativa (pranchas)', 'Libras / legendas', 'Apoio visual nas instruções']),
        ('Tecnologia assistiva', ['Material ampliado', 'Leitor de tela', 'Teclado ou mouse adaptado']),
        ('Outros', ['', '']),
    ]
    t = _tabela(doc, len(grupos), 2)
    _larguras(t, [4.0, 13.0])
    for linha, (grupo, itens) in zip(t.rows, grupos):
        _sombrear(linha.cells[0], FUNDO_ROTULO)
        _escrever(linha.cells[0], grupo, negrito=True)
        _escrever(linha.cells[1], '\n'.join('☐ %s' % i for i in itens))
        _nao_dividir(linha)
    doc.add_paragraph().paragraph_format.space_after = Pt(2)
    _caixa(doc, 'Descrição das adaptações (como e quando serão usadas)', 3.0)

    # 6. AEE
    _titulo(doc, '6. Atendimento Educacional Especializado (AEE)', 1)
    campos_aee = ['Frequência semanal', 'Duração de cada atendimento', 'Modalidade', 'Local']
    t = _tabela(doc, len(campos_aee), 2)
    _larguras(t, [5.5, 11.5])
    for linha, rotulo in zip(t.rows, campos_aee):
        _sombrear(linha.cells[0], FUNDO_ROTULO)
        _escrever(linha.cells[0], rotulo, negrito=True)
        _escrever(linha.cells[1], '☐ Individual   ☐ Pequeno grupo   ☐ Colaborativo na sala regular' if rotulo == 'Modalidade' else '')
        _altura_minima(linha, 0.9)
        _nao_dividir(linha)
    doc.add_paragraph().paragraph_format.space_after = Pt(2)
    _caixa(doc, 'Ações previstas no atendimento', 3.0)

    # 7. Família
    _titulo(doc, '7. Participação da família', 1)
    _caixa(doc, 'Combinados, orientações para casa e formas de comunicação com a família', 3.5)

    # 8. Acompanhamento
    _titulo(doc, '8. Acompanhamento e avaliação', 1)
    t = _tabela(doc, 6, 4)
    _larguras(t, [2.4, 7.0, 5.0, 2.6])
    for celula, texto in zip(t.rows[0].cells, ('Data', 'O que foi observado', 'Ajustes no plano', 'Responsável')):
        _sombrear(celula, FUNDO_CABECALHO)
        _escrever(celula, texto, negrito=True)
    _repetir_cabecalho(t.rows[0])
    for linha in t.rows[1:]:
        _altura_minima(linha, 2.0)
        _nao_dividir(linha)
    doc.add_paragraph().paragraph_format.space_after = Pt(2)
    _paragrafo(doc, 'Data prevista para a revisão deste PEI: ____ / ____ / ________', tamanho=11, depois=10)

    # 9. Assinaturas
    _titulo(doc, '9. Assinaturas', 1)
    assinantes = ['Professor(a) do AEE', 'Professor(a) da sala regular', 'Coordenação pedagógica', 'Família / responsável legal']
    t = _tabela(doc, 2, 2)
    _larguras(t, [8.5, 8.5])
    for i, nome in enumerate(assinantes):
        celula = t.rows[i // 2].cells[i % 2]
        _escrever(celula, '\n\n______________________________________\n%s\nData: ____ / ____ / ________' % nome, tamanho=10)
        _nao_dividir(t.rows[i // 2])
    for linha in t.rows:
        for celula in linha.cells:
            tc_pr = celula._tc.get_or_add_tcPr()
            bordas = OxmlElement('w:tcBorders')
            for lado in ('top', 'left', 'bottom', 'right'):
                b = OxmlElement('w:%s' % lado)
                b.set(qn('w:val'), 'nil')
                bordas.append(b)
            tc_pr.append(bordas)

    # O modelo padrão do python-docx traz <w:zoom> sem o atributo obrigatório 'percent' (inválido no esquema OOXML).
    for zoom in doc.settings.element.findall(qn('w:zoom')):
        zoom.set(qn('w:percent'), '100')

    saida = io.BytesIO()
    doc.save(saida)
    return saida.getvalue()

import os
import io
from flask import Flask, render_template, request, send_file
from docx import Document

app = Flask(__name__)

# --- FUNÇÃO AUXILIAR: NÚMERO POR EXTENSO (KWANZAS) ---
def valor_por_extenso(n):
    unidades = ['', 'um', 'dois', 'três', 'quatro', 'cinco', 'seis', 'sete', 'oito', 'nove', 'dez', 'onze', 'doze', 'treze', 'catorze', 'quinze', 'dezasseis', 'dezassete', 'dezoito', 'dezanove']
    dezenas = ['', '', 'vinte', 'trinta', 'quarenta', 'cinquenta', 'sessenta', 'setenta', 'oitenta', 'noventa']
    centenas = ['', 'cem', 'duzentos', 'trezentos', 'quatrocentos', 'quinhentos', 'seiscentos', 'setecentos', 'oitocentos', 'novecentos']

    if n == 0:
        return 'zero'

    def converter_bloco(num):
        res = ''
        if num >= 100:
            c = num // 100
            if num % 100 == 0:
                return centenas[c]
            elif c == 1:
                res += 'cento e '
            else:
                res += centenas[c] + ' e '
            num %= 100
        
        if num >= 20:
            d = num // 100 if num >= 100 else num // 10
            res += dezenas[d]
            if num % 10 != 0:
                res += ' e ' + unidades[num % 10]
        elif num > 0:
            res += unidades[num]
        return res.strip()

    resultado = ''
    if n >= 1000000:
        milhoes = n // 1000000
        resultado += 'um milhão' if milhoes == 1 else f'{converter_bloco(milhoes)} milhões'
        n %= 1000000
        if n > 0:
            resultado += ' e ' if n < 100 or n % 100 == 0 else ' '

    if n >= 1000:
        mil = n // 1000
        resultado += 'mil' if mil == 1 else f'{converter_bloco(mil)} mil'
        n %= 1000
        if n > 0:
            resultado += ' e ' if n < 100 or n % 100 == 0 else ' '

    if n > 0:
        resultado += converter_bloco(n)

    return resultado.strip()

def formatar_salario_juridico(valor_num):
    try:
        val = int(valor_num)
        extenso = valor_por_extenso(val)
        # Formata com pontos de milhar: 245475 -> 245.475
        valor_formatado = f"{val:,}".replace(",", ".")
        return f"Akz. {valor_formatado},00 ({extenso} kwanzas)"
    except Exception:
        return str(valor_num)

# --- LÓGICA DE SUBSTITUIÇÃO DO WORD ---
def substituir_tags_no_doc(doc, dados):
    # Substituir nos parágrafos normais
    for p in doc.paragraphs:
        for run in p.runs:
            for tag, valor in dados.items():
                if tag in run.text:
                    run.text = run.text.replace(tag, str(valor))

    # Substituir dentro de tabelas (ex: área de assinaturas no fim)
    for tabela in doc.tables:
        for linha in tabela.rows:
            for celula in linha.cells:
                for p in celula.paragraphs:
                    for run in p.runs:
                        for tag, valor in dados.items():
                            if tag in run.text:
                                run.text = run.text.replace(tag, str(valor))

# --- ROTAS FLASK ---
@app.route('/', methods=['GET', 'POST'])
def formulario_contrato():
    if request.method == 'POST':
        # Recolher dados do formulário HTML
        nome = request.form.get('nome', '').strip()
        estado_civil = request.form.get('estado_civil', '')
        data_nascimento = request.form.get('data_nascimento', '').strip()
        naturalidade = request.form.get('naturalidade', '').strip()
        residencia = request.form.get('residencia', '').strip()
        bi = request.form.get('bi', '').strip()
        expe_bilhete = request.form.get('expe_bilhete', '').strip()
        funcao = request.form.get('funcao', '').strip()
        inicio_contrato = request.form.get('inicio_contrato', '').strip()
        data_emissao = request.form.get('data_emissao', '').strip()
        salario_num = request.form.get('salario_num', '0').strip()

        # Gerar automaticamente o formato jurídico por extenso
        salario_completo = formatar_salario_juridico(salario_num)

        # Mapeamento exato das tags do modelo.docx
        dados_substituicao = {
            "{nome}": nome,
            "{estado_civil}": estado_civil,
            "{data_nascimento}": data_nascimento,
            "{naturalidade}": naturalidade,
            "{residencia}": residencia,
            "{bi}": bi,
            "{expe_bilhete}": expe_bilhete,
            "{funcao}": funcao,
            "{inicio_contrato}": inicio_contrato,
            "{data_emissao}": data_emissao,
            "{salario}": salario_completo
        }

        modelo_path = "modelo.docx"
        if not os.path.exists(modelo_path):
            return f"Erro: O ficheiro base '{modelo_path}' não foi encontrado no servidor.", 500

        # Abrir o documento base
        doc = Document(modelo_path)
        
        # Executar a alteração de dados
        substituir_tags_no_doc(doc, dados_substituicao)

        # Em vez de salvar no disco, guardamos num buffer em memória (ByteIO)
        # para enviar diretamente o download ao utilizador de forma limpa.
        file_stream = io.BytesIO()
        doc.save(file_stream)
        file_stream.seek(0)

        nome_ficheiro = f"Contrato_{nome.replace(' ', '_')}.docx"

        return send_file(
            file_stream,
            as_attachment=True,
            download_name=nome_ficheiro,
            mimetype="application/vnd.openxmlformats-officedocument.wordprocessingml.document"
        )

    # Se for requisição GET, apenas renderiza a página do formulário
    return render_template('formulario.html')

if __name__ == '__main__':
    # Executa o servidor em modo debug local na porta 5000
    app.run(host="0.0.0.0", port=5000, debug=False)
from flask import Flask, request, send_file, jsonify
from flask_cors import CORS
from generators.quadro_notas_generator import gerar_quadro_notas_word
from generators.contrato_generator import gerar_contrato_word
from generators.termo_imagem_generator import gerar_termo_imagem_word
import os
import base64
import json
from dotenv import load_dotenv
import google.generativeai as genai
from regras_correcao import PROMPT_REGRAS
from PIL import Image
from io import BytesIO
from num2words import num2words

# Carregar variáveis de ambiente
load_dotenv()

app = Flask(__name__)
ALLOWED_ORIGINS = [
    'https://equa-sec-apk.web.app',
    'https://app.colegioequacao.com',
    'https://equa-sec-apk.firebaseapp.com',
    r'^http://localhost(:\d+)?$',
    r'^http://127\.0\.0\.1(:\d+)?$',
]
CORS(app, resources={r'/api/*': {'origins': ALLOWED_ORIGINS}})  # Restrito às origens do app

# Rotas PIX Cantina (Mercado Pago) - sem alterar nada dos templates
from pix_cantina import register_pix_routes
register_pix_routes(app)

# Rotas Firebase Admin (gerenciamento de usuários: deletar, alterar senha, etc.)
from firebase_admin_routes import register_firebase_admin_routes
register_firebase_admin_routes(app)

# Assistente de Redação: login + limite (ver essay_guard.py)
from essay_guard import essay_guard

from gdrive_sala_equacao import register_gdrive_sala_routes
register_gdrive_sala_routes(app)
from simulados_drive import register_simulados_drive_routes
register_simulados_drive_routes(app)

def converter_desconto_extenso(desconto_str):
    """Converte desconto numérico para extenso com decimais corretos"""
    try:
        valor = float(desconto_str.replace(',', '.'))
        
        # Separar parte inteira e decimal
        partes = str(valor).split('.')
        parte_inteira = int(partes[0])
        
        # Converter parte inteira
        extenso_inteira = num2words(parte_inteira, lang='pt_BR')
        
        # Se tem parte decimal
        if len(partes) > 1 and partes[1] != '0':
            parte_decimal = partes[1].ljust(2, '0')[:2]  # Pegar 2 dígitos
            decimal_num = int(parte_decimal)
            extenso_decimal = num2words(decimal_num, lang='pt_BR')
            return f"{extenso_inteira} vírgula {extenso_decimal} por cento"
        else:
            return f"{extenso_inteira} por cento"
    except:
        return desconto_str

@app.route('/')
def home():
    return jsonify({
        'status': 'online',
        'message': 'Template App API - Servidor rodando!',
        'endpoints': [
            '/api/gerar-quadro-notas',
            '/api/gerar-contrato',
            '/api/gerar-termo-imagem',
            '/api/transcrever',
            '/api/corrigir',
            '/api/pix/check',
            '/api/pix/create',
            '/api/pix/status/<txid>',
            '/api/pix/confirm-debt',
            '/api/pix/settle-debt-balance',
            '/api/admin/check',
            '/api/admin/delete-user',
            '/api/admin/update-password',
            '/api/admin/update-user',
            '/api/sala-equacao/drive-status',
            '/api/sala-equacao/drive-conectar',
            '/api/sala-equacao/upload',
        ]
    })

from gdrive_sala_equacao import _verify_professor_or_admin as _verify_doc_staff

@app.route('/api/gerar-quadro-notas', methods=['POST'])
def gerar_quadro_notas():
    """
    Endpoint para gerar Quadro de Notas em Word
    Recebe JSON com dados do quadro e retorna arquivo .docx
    """
    _uid, _udata, _auth_err = _verify_doc_staff()
    if _auth_err is not None:
        return _auth_err
    try:
        dados = request.json
        
        if not dados:
            return jsonify({'error': 'Nenhum dado recebido'}), 400
        
        # Gerar documento Word
        arquivo = gerar_quadro_notas_word(dados)
        
        # Nome do arquivo para download
        turma = dados.get('turma', 'Turma').replace(' ', '_')
        bimestre = dados.get('bimestre', 'Bimestre').replace(' ', '_')
        ano = dados.get('ano', '2026')
        nome_arquivo = f'Quadro_Notas_{turma}_{bimestre}_{ano}.docx'
        
        # Retornar arquivo para download
        return send_file(
            arquivo,
            mimetype='application/vnd.openxmlformats-officedocument.wordprocessingml.document',
            as_attachment=True,
            download_name=nome_arquivo
        )
    except FileNotFoundError as e:
        return jsonify({'error': f'Template não encontrado: {str(e)}'}), 404
    except Exception as e:
        print(f'Erro ao gerar quadro de notas: {str(e)}')
        import traceback
        traceback.print_exc()
        return jsonify({'error': str(e)}), 500

@app.route('/api/gerar-contrato', methods=['POST'])
def gerar_contrato():
    """
    Endpoint para gerar Contrato em Word
    Recebe JSON com dados do contrato e retorna arquivo .docx
    """
    _uid, _udata, _auth_err = _verify_doc_staff()
    if _auth_err is not None:
        return _auth_err
    try:
        dados = request.json
        
        if not dados:
            return jsonify({'error': 'Nenhum dado recebido'}), 400
        
        # Converter desconto para extenso se houver
        if 'desconto' in dados and dados['desconto']:
            dados['desconto_extenso'] = converter_desconto_extenso(dados['desconto'])
        
        # Gerar documento Word
        arquivo = gerar_contrato_word(dados)
        
        # Nome do arquivo para download
        nome_aluno = dados.get('nome_aluno', 'Aluno').replace(' ', '_')
        ano = dados.get('ano_letivo', '2027')
        tem_desconto = dados.get('tem_desconto', False)
        tipo = 'Desconto' if tem_desconto else 'Normal'
        nome_arquivo = f'Contrato_{tipo}_{nome_aluno}_{ano}.docx'
        
        # Retornar arquivo para download
        return send_file(
            arquivo,
            mimetype='application/vnd.openxmlformats-officedocument.wordprocessingml.document',
            as_attachment=True,
            download_name=nome_arquivo
        )
    except FileNotFoundError as e:
        return jsonify({'error': f'Template não encontrado: {str(e)}'}), 404
    except Exception as e:
        print(f'Erro ao gerar contrato: {str(e)}')
        import traceback
        traceback.print_exc()
        return jsonify({'error': str(e)}), 500

@app.route('/api/gerar-termo-imagem', methods=['POST'])
def gerar_termo_imagem():
    """
    Endpoint para gerar Termo de Imagem e Voz em Word
    Recebe JSON com dados do termo e retorna arquivo .docx
    """
    _uid, _udata, _auth_err = _verify_doc_staff()
    if _auth_err is not None:
        return _auth_err
    try:
        dados = request.json
        
        if not dados:
            return jsonify({'error': 'Nenhum dado recebido'}), 400
        
        # Gerar documento Word
        arquivo = gerar_termo_imagem_word(dados)
        
        # Nome do arquivo para download
        nome_aluno = dados.get('nome_aluno', 'Aluno').replace(' ', '_')
        tipo_termo = dados.get('tipo_termo', 'institucional')
        tipo_nome = 'Publicidade' if tipo_termo == 'publicidade' else 'Institucional'
        nome_arquivo = f'Termo_Imagem_Voz_{tipo_nome}_{nome_aluno}.docx'
        
        # Retornar arquivo para download
        return send_file(
            arquivo,
            mimetype='application/vnd.openxmlformats-officedocument.wordprocessingml.document',
            as_attachment=True,
            download_name=nome_arquivo
        )
    except FileNotFoundError as e:
        return jsonify({'error': f'Template não encontrado: {str(e)}'}), 404
    except Exception as e:
        print(f'Erro ao gerar termo de imagem: {str(e)}')
        import traceback
        traceback.print_exc()
        return jsonify({'error': str(e)}), 500

@app.route('/api/transcrever', methods=['POST'])
def transcrever_redacao():
    """
    Endpoint para transcrever redação manuscrita via OCR usando Google Gemini
    Recebe imagem em Base64 e retorna texto transcrito
    """
    _guard = essay_guard('transcrever')
    if _guard is not None:
        return _guard
    try:
        dados = request.json
        
        if not dados or 'imagem' not in dados:
            return jsonify({'error': 'Imagem não fornecida'}), 400
        
        # Configurar API do Gemini
        api_key = os.getenv('GEMINI_API_KEY')
        if not api_key:
            raise Exception('GEMINI_API_KEY não configurada nas variáveis de ambiente')
        genai.configure(api_key=api_key)
        
        # Decodificar imagem Base64
        imagem_base64 = dados['imagem']
        if ',' in imagem_base64:
            imagem_base64 = imagem_base64.split(',')[1]
        
        imagem_bytes = base64.b64decode(imagem_base64)
        imagem = Image.open(BytesIO(imagem_bytes))
        
        # Prompt para OCR
        prompt_ocr = """Aja como um OCR especializado em transcrever redações manuscritas.
        
Transcreva EXATAMENTE o que você vê na imagem, palavra por palavra.
NÃO corrija erros ortográficos ou gramaticais.
NÃO adicione ou remova palavras.
NÃO interprete ou melhore o texto.
Apenas transcreva fielmente o que está escrito.

IMPORTANTE: Se houver um hífen (-) no final de uma linha para quebrar uma palavra, REMOVA o hífen e junte a palavra na linha seguinte.
Exemplo: Se está escrito "desenvolvi-\nmento", transcreva como "desenvolvimento".
        
Se houver palavras ilegíveis, marque com [ilegível].
Mantenha a estrutura de parágrafos."""
        
        # Sistema de fallback: tenta múltiplos modelos
        modelos = [
            'models/gemini-2.5-flash',      # Melhor: mais recente e rápido
            'models/gemini-flash-latest',   # Fallback 1: sempre atualizado
            'models/gemini-2.5-pro'         # Fallback 2: mais poderoso
        ]
        
        texto_transcrito = None
        ultimo_erro = None
        
        for modelo_nome in modelos:
            try:
                print(f'🔄 Tentando modelo: {modelo_nome}')
                model = genai.GenerativeModel(modelo_nome)
                response = model.generate_content([prompt_ocr, imagem])
                texto_transcrito = response.text
                print(f'✅ Sucesso com modelo: {modelo_nome}')
                break  # Sucesso! Sair do loop
            except Exception as e:
                ultimo_erro = str(e)
                print(f'❌ Falha com {modelo_nome}: {ultimo_erro}')
                continue  # Tentar próximo modelo
        
        # Se nenhum modelo funcionou, retornar erro
        if texto_transcrito is None:
            raise Exception(f'Nenhum modelo funcionou. Último erro: {ultimo_erro}')
        
        return jsonify({
            'sucesso': True,
            'texto': texto_transcrito
        })
        
    except Exception as e:
        print(f'Erro ao transcrever: {str(e)}')
        import traceback
        traceback.print_exc()
        return jsonify({'error': str(e)}), 500

@app.route('/api/corrigir', methods=['POST'])
def corrigir_redacao():
    """
    Endpoint para corrigir redação usando Google Gemini
    Recebe JSON com tema e texto, retorna correção estruturada
    """
    _guard = essay_guard('corrigir')
    if _guard is not None:
        return _guard
    try:
        dados = request.json
        
        if not dados or 'tema' not in dados or 'texto' not in dados:
            return jsonify({'error': 'Tema e texto são obrigatórios'}), 400
        
        tema = dados['tema']
        texto = dados['texto']
        
        # Configurar API do Gemini
        api_key = os.getenv('GEMINI_API_KEY')
        if not api_key:
            raise Exception('GEMINI_API_KEY não configurada nas variáveis de ambiente')
        genai.configure(api_key=api_key)
        
        # Montar prompt completo
        prompt_completo = f"""{PROMPT_REGRAS}

=== TEMA PROPOSTO ===
{tema}

=== REDAÇÃO DO ALUNO ===
{texto}

=== INSTRUÇÕES FINAIS ===
Analise a redação acima considerando o tema proposto e os critérios estabelecidos.
Retorne APENAS um JSON válido (sem markdown, sem ```json) com a seguinte estrutura:
{{
  "tema_compreendido": "Sim/Não (e se houve tangenciamento)",
  "nota_estimada": "Entre X.X e Y.Y",
  "detalhes_competencias": {{
    "comp1_escrita": "Nota estimada (0-2.0) e comentários sobre erros gramaticais/crase/pontuação.",
    "comp2_tema_estrutura": "Nota estimada (0-2.0) e comentários sobre a estrutura do texto.",
    "comp3_argumentacao": "Nota estimada (0-2.0) e comentários sobre a defesa do ponto de vista.",
    "comp4_coesao": "Nota estimada (0-2.0) e comentários sobre uso de conectivos e repetições.",
    "comp5_proposta": "Nota estimada (0-2.0) e verificação dos 5 elementos."
  }},
  "pontos_fortes": ["Lista de acertos"],
  "pontos_a_melhorar": ["Lista de erros específicos"],
  "conselho_final": "Mensagem motivadora focada na aprovação (CEFET/IFRJ/PEDRO II). Lembre-se: este é um aluno de 9º ano, não um vestibulando."
}}"""
        
        # Sistema de fallback: tenta múltiplos modelos
        modelos = [
            'models/gemini-2.5-flash',      # Melhor: mais recente e rápido
            'models/gemini-flash-latest',   # Fallback 1: sempre atualizado
            'models/gemini-2.5-pro'         # Fallback 2: mais poderoso
        ]
        
        resposta_texto = None
        ultimo_erro = None
        
        for modelo_nome in modelos:
            try:
                print(f'🔄 Tentando modelo: {modelo_nome}')
                model = genai.GenerativeModel(modelo_nome)
                response = model.generate_content(prompt_completo)
                resposta_texto = response.text.strip()
                print(f'✅ Sucesso com modelo: {modelo_nome}')
                break  # Sucesso! Sair do loop
            except Exception as e:
                ultimo_erro = str(e)
                print(f'❌ Falha com {modelo_nome}: {ultimo_erro}')
                continue  # Tentar próximo modelo
        
        # Se nenhum modelo funcionou, retornar erro
        if resposta_texto is None:
            raise Exception(f'Nenhum modelo funcionou. Último erro: {ultimo_erro}')
        
        # Limpar markdown se houver
        if resposta_texto.startswith('```'):
            resposta_texto = resposta_texto.split('\n', 1)[1]
            resposta_texto = resposta_texto.rsplit('```', 1)[0]
        
        # Parsear JSON
        correcao = json.loads(resposta_texto)
        
        return jsonify({
            'sucesso': True,
            'correcao': correcao
        })
        
    except json.JSONDecodeError as e:
        print(f'Erro ao parsear JSON da IA: {str(e)}')
        print(f'Resposta recebida: {resposta_texto}')
        return jsonify({
            'error': 'Erro ao processar resposta da IA',
            'detalhes': str(e),
            'resposta_bruta': resposta_texto
        }), 500
    except Exception as e:
        print(f'Erro ao corrigir: {str(e)}')
        import traceback
        traceback.print_exc()
        return jsonify({'error': str(e)}), 500

if __name__ == '__main__':
    import os
    port = int(os.environ.get('PORT', 5000))
    
    print('=' * 60)
    print('🚀 Template App API Server')
    print('=' * 60)
    print(f'Servidor rodando na porta: {port}')
    print('Endpoint disponível: /api/gerar-quadro-notas')
    print('=' * 60)
    app.run(debug=False, host='0.0.0.0', port=port)

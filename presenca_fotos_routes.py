"""
Rotas de fotos de presença RFID (armazenadas no NAS da escola).

- POST   /api/presenca/foto            (cantina ou admin)
- GET    /api/presenca/foto/<rel_path> (admin)
- DELETE /api/presenca/foto/<rel_path> (admin; uso de manutenção/limpeza)

No Render, PRESENCA_FOTOS_DIR não é definido → retorna 503 ("NAS only") sem
quebrar nada do restante da API.
"""

from flask import Blueprint, request, jsonify, send_file
import base64
import datetime
import os
import re
import shutil
import threading
import time

presenca_fotos_bp = Blueprint('presenca_fotos', __name__, url_prefix='/api/presenca')

_DATE_RE = re.compile(r'^\d{4}-\d{2}-\d{2}$')
_ID_RE = re.compile(r'[^A-Za-z0-9_-]')
_REL_PATH_RE = re.compile(r'^\d{4}-\d{2}-\d{2}/[A-Za-z0-9_-]{1,100}\.jpg$')
_MAX_PHOTO_BYTES = 512 * 1024  # 512 KB (tablet envia ~40 KB)
_RETENTION_DAYS = int(os.getenv('PRESENCA_FOTOS_RETENTION_DAYS', '180'))
_cleanup_started = False


def _get_fotos_dir():
    d = (os.getenv('PRESENCA_FOTOS_DIR') or '').strip()
    return d if d else None


def _today_brt():
    tz = datetime.timezone(datetime.timedelta(hours=-3))
    return datetime.datetime.now(tz).strftime('%Y-%m-%d')


def _extract_token():
    auth_header = request.headers.get('Authorization', '')
    if auth_header.startswith('Bearer '):
        return auth_header[7:].strip()
    token_q = (request.args.get('token') or '').strip()
    if token_q:
        return token_q
    return None


def _verify_user(allow_cantina=False):
    from firebase_admin_routes import _init_firebase
    if not _init_firebase():
        return None, None, ('Firebase Admin não configurado neste servidor', 503)

    token = _extract_token()
    if not token:
        return None, None, ('Token de autenticação ausente', 401)

    try:
        from firebase_admin import auth, db
        decoded = auth.verify_id_token(token)
        uid = decoded.get('uid')
        if not uid:
            return None, None, ('UID não encontrado no token', 401)

        user_data = db.reference(f'usuarios/{uid}').get() or {}
        role = str(user_data.get('role') or '').strip()
        is_admin = (
            role == 'admin'
            or role == 'profAdmin'
            or user_data.get('isProfAdmin') is True
        )
        email = str(user_data.get('email') or decoded.get('email') or '').strip().lower()
        is_cantina = email == 'cantina@colegioequacao.com'

        if is_admin:
            return uid, 'admin', None
        if allow_cantina and is_cantina:
            return uid, 'cantina', None

        return None, None, ('Sem permissão para esta operação', 403)
    except Exception as e:
        return None, None, (f'Token inválido: {str(e)}', 401)


def _cleanup_old_photos_once():
    base_dir = _get_fotos_dir()
    if not base_dir or not os.path.isdir(base_dir):
        return 0
    removed = 0
    cutoff_date = datetime.date.today() - datetime.timedelta(days=_RETENTION_DAYS)
    cutoff_ts = time.time() - (_RETENTION_DAYS * 86400)
    try:
        for entry in os.listdir(base_dir):
            full = os.path.join(base_dir, entry)
            if os.path.isdir(full) and _DATE_RE.match(entry):
                try:
                    y, m, d = [int(x) for x in entry.split('-')]
                    if datetime.date(y, m, d) < cutoff_date:
                        shutil.rmtree(full, ignore_errors=True)
                        removed += 1
                        continue
                except Exception:
                    pass
                # Também limpa arquivos antigos soltos dentro da pasta
                try:
                    for fname in os.listdir(full):
                        fpath = os.path.join(full, fname)
                        if os.path.isfile(fpath) and os.path.getmtime(fpath) < cutoff_ts:
                            os.remove(fpath)
                            removed += 1
                    if not os.listdir(full):
                        os.rmdir(full)
                except Exception:
                    pass
    except Exception as e:
        print(f'[presenca_fotos] erro na limpeza automática: {e}')
    return removed


def _start_cleanup_thread():
    global _cleanup_started
    if _cleanup_started:
        return
    if not _get_fotos_dir():
        return
    _cleanup_started = True

    def _loop():
        time.sleep(60)
        while True:
            try:
                n = _cleanup_old_photos_once()
                if n > 0:
                    print(f'[presenca_fotos] limpeza automática removeu {n} item(ns) > {_RETENTION_DAYS}d')
            except Exception as e:
                print(f'[presenca_fotos] erro no loop de limpeza: {e}')
            time.sleep(86400)

    t = threading.Thread(target=_loop, daemon=True, name='presenca-fotos-cleanup')
    t.start()


@presenca_fotos_bp.route('/foto', methods=['POST'])
def upload_presenca_foto():
    base_dir = _get_fotos_dir()
    if not base_dir:
        return jsonify({
            'error': 'Armazenamento de fotos disponível apenas no servidor da escola (NAS)',
            'nasOnly': True,
        }), 503

    uid, role, err = _verify_user(allow_cantina=True)
    if err:
        return jsonify({'error': err[0]}), err[1]

    raw_bytes = None
    data_str = None
    ficha_id = None
    ts_str = None

    if request.content_type and 'multipart/form-data' in request.content_type:
        f = request.files.get('file') or request.files.get('foto')
        if f is None:
            return jsonify({'error': 'Arquivo de foto ausente'}), 400
        raw_bytes = f.read(_MAX_PHOTO_BYTES + 1)
        data_str = (request.form.get('data') or '').strip()
        ficha_id = (request.form.get('fichaId') or '').strip()
        ts_str = (request.form.get('timestamp') or '').strip()
    else:
        body = request.get_json(silent=True) or {}
        b64 = (body.get('imageBase64') or body.get('fotoBase64') or '').strip()
        if not b64:
            return jsonify({'error': 'Campo imageBase64 ausente'}), 400
        if ',' in b64 and b64.startswith('data:'):
            b64 = b64.split(',', 1)[1]
        try:
            raw_bytes = base64.b64decode(b64, validate=True)
        except Exception:
            return jsonify({'error': 'Base64 inválido'}), 400
        data_str = str(body.get('data') or '').strip()
        ficha_id = str(body.get('fichaId') or '').strip()
        ts_str = str(body.get('timestamp') or '').strip()

    if not raw_bytes or len(raw_bytes) < 64:
        return jsonify({'error': 'Foto vazia ou inválida'}), 400
    if len(raw_bytes) > _MAX_PHOTO_BYTES:
        return jsonify({'error': f'Foto excede o limite de {_MAX_PHOTO_BYTES // 1024} KB'}), 413
    # Verifica cabeçalho JPEG (FF D8 FF)
    if not raw_bytes.startswith(b'\xff\xd8\xff'):
        return jsonify({'error': 'Formato inválido: esperado JPEG'}), 400

    if not data_str or not _DATE_RE.match(data_str):
        data_str = _today_brt()

    clean_ficha = _ID_RE.sub('', ficha_id)[:60] or 'sem_ficha'
    clean_ts = re.sub(r'[^0-9]', '', ts_str)[:20] or str(int(time.time() * 1000))

    rel_path = f'{data_str}/{clean_ficha}_{clean_ts}.jpg'
    day_dir = os.path.join(base_dir, data_str)
    full_path = os.path.join(base_dir, rel_path)

    # Garante que permanece dentro de base_dir
    real_base = os.path.realpath(base_dir)
    os.makedirs(day_dir, exist_ok=True)
    real_full = os.path.realpath(full_path)
    if not real_full.startswith(real_base + os.sep):
        return jsonify({'error': 'Caminho inválido'}), 400

    with open(real_full, 'wb') as out:
        out.write(raw_bytes)

    return jsonify({
        'ok': True,
        'fotoPath': rel_path,
        'bytes': len(raw_bytes),
    }), 200


@presenca_fotos_bp.route('/foto/<path:rel_path>', methods=['GET'])
def get_presenca_foto(rel_path):
    base_dir = _get_fotos_dir()
    if not base_dir:
        return jsonify({
            'error': 'Armazenamento de fotos disponível apenas no servidor da escola (NAS)',
            'nasOnly': True,
        }), 503

    uid, role, err = _verify_user(allow_cantina=False)
    if err:
        return jsonify({'error': err[0]}), err[1]

    rel_path = (rel_path or '').strip().lstrip('/')
    if not _REL_PATH_RE.match(rel_path):
        return jsonify({'error': 'Caminho de foto inválido'}), 400

    real_base = os.path.realpath(base_dir)
    real_full = os.path.realpath(os.path.join(base_dir, rel_path))
    if not real_full.startswith(real_base + os.sep) or not os.path.isfile(real_full):
        return jsonify({'error': 'Foto não encontrada'}), 404

    resp = send_file(real_full, mimetype='image/jpeg', conditional=True)
    resp.headers['Cache-Control'] = 'private, max-age=86400'
    return resp


@presenca_fotos_bp.route('/foto/<path:rel_path>', methods=['DELETE'])
def delete_presenca_foto(rel_path):
    base_dir = _get_fotos_dir()
    if not base_dir:
        return jsonify({'error': 'NAS only', 'nasOnly': True}), 503

    uid, role, err = _verify_user(allow_cantina=False)
    if err:
        return jsonify({'error': err[0]}), err[1]

    rel_path = (rel_path or '').strip().lstrip('/')
    if not _REL_PATH_RE.match(rel_path):
        return jsonify({'error': 'Caminho de foto inválido'}), 400

    real_base = os.path.realpath(base_dir)
    real_full = os.path.realpath(os.path.join(base_dir, rel_path))
    if not real_full.startswith(real_base + os.sep):
        return jsonify({'error': 'Caminho inválido'}), 400
    if not os.path.isfile(real_full):
        return jsonify({'ok': True, 'deleted': False}), 200

    os.remove(real_full)
    return jsonify({'ok': True, 'deleted': True}), 200


def register_presenca_fotos_routes(app):
    app.register_blueprint(presenca_fotos_bp)
    _start_cleanup_thread()

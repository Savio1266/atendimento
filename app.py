# app.py
from __future__ import annotations
import os
from datetime import datetime, date, time
from typing import Optional, Dict, Any, List

from flask import (
    Flask, render_template, request, redirect,
    url_for, flash, send_file, jsonify, abort
)
from flask_sqlalchemy import SQLAlchemy
from flask_login import (
    LoginManager, UserMixin, login_user, logout_user, current_user, login_required
)
from werkzeug.security import generate_password_hash, check_password_hash
from io import BytesIO
from docx import Document
from docx.shared import Pt, Inches
from markupsafe import Markup, escape
from sqlalchemy import text
from sqlalchemy.orm import load_only

# ------------------------------------------------------------------------------#
# Configuração básica
# ------------------------------------------------------------------------------#

app = Flask(__name__)
app.config["SECRET_KEY"] = os.environ.get("SECRET_KEY", "dev-secret-key-change-me")
# DB na pasta instance/ (fora do controle de versão)
os.makedirs(os.path.join(app.root_path, "instance"), exist_ok=True)
app.config["SQLALCHEMY_DATABASE_URI"] = "sqlite:///" + os.path.join(app.root_path, "instance", "cef07.db")
app.config["SQLALCHEMY_TRACK_MODIFICATIONS"] = False

db = SQLAlchemy(app)

login_manager = LoginManager(app)
login_manager.login_view = "auth"

# ------------------------------------------------------------------------------#
# Constantes / Choices
# ------------------------------------------------------------------------------#

ROLES = (
    "MODERADOR",
    "DIRECAO",
    "SUPERVISOR_PEDAGOGICO",
    "SUPERVISOR_ADMINISTRATIVO",
    "COORDENACAO",
)

USER_STATUS = ("PENDENTE", "APROVADO", "RECUSADO")
TURNOS = ("MATUTINO", "VESPERTINO")
CONVOC_STATUS = ("ENVIADA", "CONFIRMADA", "REMARCADA", "AUSENTE", "REALIZADA", "CANCELADA")

# ------------------------------------------------------------------------------#
# Filtros/Contexto de Template
# ------------------------------------------------------------------------------#

@app.template_filter("nl2br")
def nl2br(s: Optional[str]) -> Markup:
    return Markup("<br>".join(escape(s or "").splitlines()))

@app.context_processor
def inject_now():
    return {"now": datetime.now}

# ------------------------------------------------------------------------------#
# Modelos
# ------------------------------------------------------------------------------#

class User(UserMixin, db.Model):
    id = db.Column(db.Integer, primary_key=True)
    username = db.Column(db.String(120), unique=True, nullable=False, index=True)
    password_hash = db.Column(db.String(255), nullable=False)
    role = db.Column(db.String(40), nullable=False)
    status = db.Column(db.String(20), nullable=False, default="PENDENTE")
    created_at = db.Column(db.DateTime, default=datetime.now)
    last_login_at = db.Column(db.DateTime)

    def set_password(self, pw: str):
        self.password_hash = generate_password_hash(pw)

    def check_password(self, pw: str) -> bool:
        return check_password_hash(self.password_hash, pw)

    def get_id(self):
        return str(self.id)


class Turma(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    nome = db.Column(db.String(80), nullable=False)
    turno = db.Column(db.String(20), nullable=False)  # MATUTINO / VESPERTINO
    created_at = db.Column(db.DateTime, default=datetime.now)


class Aluno(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    nome = db.Column(db.String(160), nullable=False, index=True)
    turno = db.Column(db.String(20), nullable=False)
    turma_id = db.Column(db.Integer, db.ForeignKey("turma.id"), nullable=False, index=True)
    nascimento = db.Column(db.Date, nullable=True)
    created_at = db.Column(db.DateTime, default=datetime.now)

    turma = db.relationship("Turma")


class Responsavel(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    nome = db.Column(db.String(160), nullable=False, index=True)
    parentesco = db.Column(db.String(60), nullable=True)
    telefone1 = db.Column(db.String(40), nullable=True)
    telefone2 = db.Column(db.String(40), nullable=True)
    email = db.Column(db.String(160), nullable=True)
    created_at = db.Column(db.DateTime, default=datetime.now)


class AlunoResponsavel(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    aluno_id = db.Column(db.Integer, db.ForeignKey("aluno.id"), nullable=False, index=True)
    responsavel_id = db.Column(db.Integer, db.ForeignKey("responsavel.id"), nullable=False, index=True)
    principal = db.Column(db.Boolean, default=False)

    aluno = db.relationship("Aluno", backref="vinculos")
    responsavel = db.relationship("Responsavel")


class Atendimento(db.Model):
    id = db.Column(db.Integer, primary_key=True)

    # Protocolo único (opcional, se informado)
    protocolo = db.Column(db.String(40), unique=True, nullable=True, index=True)

    aluno_id = db.Column(db.Integer, db.ForeignKey("aluno.id"), nullable=False, index=True)
    turma_id = db.Column(db.Integer, db.ForeignKey("turma.id"), nullable=False, index=True)
    responsavel_id = db.Column(db.Integer, db.ForeignKey("responsavel.id"), nullable=True, index=True)

    envolve_professor = db.Column(db.Boolean, default=False)
    professor_nome = db.Column(db.String(160), nullable=True)

    data_atendimento = db.Column(db.Date, nullable=False)
    hora_atendimento = db.Column(db.Time, nullable=True)

    assunto = db.Column(db.String(200), nullable=True)
    relato = db.Column(db.Text, nullable=False)
    combinados = db.Column(db.Text, nullable=True)

    retorno_previsto = db.Column(db.Boolean, default=False)
    retorno_em = db.Column(db.DateTime, nullable=True)
    retorno_realizado = db.Column(db.Boolean, default=False)

    reuniao_agendada = db.Column(db.Boolean, default=False)
    reuniao_data = db.Column(db.DateTime, nullable=True)
    reuniao_realizada = db.Column(db.Boolean, default=False)

    atendido_por_user_id = db.Column(db.Integer, db.ForeignKey("user.id"), nullable=False)
    atendido_por_papel = db.Column(db.String(40), nullable=False)

    criado_em = db.Column(db.DateTime, default=datetime.now)
    atualizado_em = db.Column(db.DateTime, default=datetime.now, onupdate=datetime.now)

    aluno = db.relationship("Aluno")
    turma = db.relationship("Turma")
    responsavel = db.relationship("Responsavel")
    autor = db.relationship("User")


class Ocorrencia(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    aluno_id = db.Column(db.Integer, db.ForeignKey("aluno.id"), nullable=False, index=True)
    turma_id = db.Column(db.Integer, db.ForeignKey("turma.id"), nullable=False, index=True)
    data_registro = db.Column(db.DateTime, nullable=False, default=datetime.now)

    descricao = db.Column(db.Text, nullable=False)
    medidas = db.Column(db.Text, nullable=True)

    registrado_por_user_id = db.Column(db.Integer, db.ForeignKey("user.id"), nullable=False)
    registrado_por_papel = db.Column(db.String(40), nullable=False)

    criado_em = db.Column(db.DateTime, default=datetime.now)
    atualizado_em = db.Column(db.DateTime, default=datetime.now, onupdate=datetime.now)

    aluno = db.relationship("Aluno")
    turma = db.relationship("Turma")
    autor = db.relationship("User")


class Convocacao(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    aluno_id = db.Column(db.Integer, db.ForeignKey("aluno.id"), nullable=False, index=True)
    turma_id = db.Column(db.Integer, db.ForeignKey("turma.id"), nullable=False, index=True)
    responsavel_id = db.Column(db.Integer, db.ForeignKey("responsavel.id"), nullable=False, index=True)

    motivo = db.Column(db.Text, nullable=False)
    datahora = db.Column(db.DateTime, nullable=False)
    canal_contato = db.Column(db.String(40), nullable=True)
    status = db.Column(db.String(20), nullable=False, default="ENVIADA")
    confirmada_por = db.Column(db.String(160), nullable=True)
    observacoes = db.Column(db.Text, nullable=True)

    criado_por_user_id = db.Column(db.Integer, db.ForeignKey("user.id"), nullable=False)
    criado_por_papel = db.Column(db.String(40), nullable=False)

    criado_em = db.Column(db.DateTime, default=datetime.now)
    atualizado_em = db.Column(db.DateTime, default=datetime.now, onupdate=datetime.now)

    aluno = db.relationship("Aluno")
    turma = db.relationship("Turma")
    responsavel = db.relationship("Responsavel")
    autor = db.relationship("User")


class AuditLog(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    user_id = db.Column(db.Integer, db.ForeignKey("user.id"))
    acao = db.Column(db.String(40))  # CREATE/UPDATE/DELETE/EXPORT/DOWNLOAD_DOCX
    obj_tipo = db.Column(db.String(40))
    obj_id = db.Column(db.Integer)
    timestamp = db.Column(db.DateTime, default=datetime.now)
    usuario = db.relationship("User")

# ------------------------------------------------------------------------------#
# Utilitários
# ------------------------------------------------------------------------------#

@login_manager.user_loader
def load_user(user_id):
    return User.query.get(int(user_id))

def ensure_moderator():
    """Garante que o usuário moderador exista."""
    u = User.query.filter_by(username="SAVIO").first()
    if not u:
        u = User(username="SAVIO", role="MODERADOR", status="APROVADO")
        u.set_password("Ws396525$")
        db.session.add(u)
        db.session.commit()

@app.before_request
def guard():
    # Rotas públicas
    if request.path == "/" or request.path.startswith("/static"):
        return
    if request.endpoint in ("auth", "login", "register"):
        return
    # Bloqueio de não aprovados
    if current_user.is_authenticated:
        if current_user.role != "MODERADOR" and current_user.status != "APROVADO":
            logout_user()
            flash("Seu cadastro ainda não foi aprovado.", "warning")
            return redirect(url_for("auth"))
    return

# ------------------------------------------------------------------------------#
# Views: Autenticação
# ------------------------------------------------------------------------------#

@app.route("/", methods=["GET"])
def auth():
    return render_template("auth.html", roles=[r for r in ROLES if r != "MODERADOR"])

@app.route("/login", methods=["POST"])
def login():
    username = request.form.get("username", "").strip()
    password = request.form.get("password", "")
    user = User.query.filter_by(username=username).first()
    if not user or not user.check_password(password):
        flash("Usuário/senha inválidos.", "danger")
        return redirect(url_for("auth"))
    if user.role != "MODERADOR" and user.status != "APROVADO":
        flash("Aguardando aprovação do moderador.", "warning")
        return redirect(url_for("auth"))
    user.last_login_at = datetime.now()
    db.session.commit()
    login_user(user)
    return redirect(url_for("dashboard"))

@app.route("/register", methods=["POST"])
def register():
    username = request.form.get("username", "").strip()
    password = request.form.get("password", "")
    role = request.form.get("role", "")
    if role not in ROLES or role == "MODERADOR":
        flash("Perfil inválido.", "danger")
        return redirect(url_for("auth"))
    if not username or not password:
        flash("Preencha usuário e senha.", "warning")
        return redirect(url_for("auth"))
    if User.query.filter_by(username=username).first():
        flash("Usuário já existe.", "danger")
        return redirect(url_for("auth"))

    u = User(username=username, role=role, status="PENDENTE")
    u.set_password(password)
    db.session.add(u)
    db.session.commit()
    flash("Cadastro enviado. Aguarde aprovação do moderador.", "success")
    return redirect(url_for("auth"))

@app.route("/logout")
@login_required
def logout():
    logout_user()
    return redirect(url_for("auth"))

# ------------------------------------------------------------------------------#
# Aprovação (Moderador)
# ------------------------------------------------------------------------------#

def require_moderator():
    if not current_user.is_authenticated or current_user.role != "MODERADOR":
        abort(403)

@app.route("/aprovacoes")
@login_required
def aprovacoes():
    require_moderator()
    pendentes = User.query.filter(User.role != "MODERADOR", User.status == "PENDENTE").all()
    recusados = User.query.filter(User.role != "MODERADOR", User.status == "RECUSADO").all()
    aprovados = User.query.filter(User.role != "MODERADOR", User.status == "APROVADO").all()
    return render_template("aprovacao_usuarios.html", pendentes=pendentes, aprovados=aprovados, recusados=recusados)

@app.post("/aprovacoes/<int:user_id>/aprovar")
@login_required
def aprovar_usuario(user_id):
    require_moderator()
    u = User.query.get_or_404(user_id)
    if u.role == "MODERADOR":
        abort(400)
    u.status = "APROVADO"
    db.session.commit()
    flash(f"Usuário {u.username} aprovado.", "success")
    return redirect(url_for("aprovacoes"))

@app.post("/aprovacoes/<int:user_id>/recusar")
@login_required
def recusar_usuario(user_id):
    require_moderator()
    u = User.query.get_or_404(user_id)
    if u.role == "MODERADOR":
        abort(400)
    u.status = "RECUSADO"
    db.session.commit()
    flash(f"Usuário {u.username} recusado.", "info")
    return redirect(url_for("aprovacoes"))

# ------------------------------------------------------------------------------#
# Dashboard / Métricas
# ------------------------------------------------------------------------------#

@app.route("/dashboard")
@login_required
def dashboard():
    return render_template("dashboard.html")

@app.get("/metricas")
@login_required
def metricas():
    hoje = date.today()
    atendimentos_hoje = Atendimento.query.filter(Atendimento.data_atendimento == hoje).count()
    convocs_hoje = Convocacao.query.filter(db.func.date(Convocacao.datahora) == hoje).count()
    mes_atual = hoje.month
    ano_atual = hoje.year
    ocorrencias_mes = Ocorrencia.query.filter(
        db.extract("month", Ocorrencia.data_registro) == mes_atual,
        db.extract("year", Ocorrencia.data_registro) == ano_atual
    ).count()

    top_alunos = db.session.query(
        Aluno.nome, db.func.count(Atendimento.id)
    ).join(Atendimento, Atendimento.aluno_id == Aluno.id).group_by(Aluno.id).order_by(
        db.desc(db.func.count(Atendimento.id))
    ).limit(5).all()

    top_familias = db.session.query(
        Responsavel.nome, db.func.count(Atendimento.id)
    ).join(Atendimento, Atendimento.responsavel_id == Responsavel.id).group_by(Responsavel.id).order_by(
        db.desc(db.func.count(Atendimento.id))
    ).limit(5).all()

    return jsonify({
        "atendimentos_hoje": atendimentos_hoje,
        "convocacoes_hoje": convocs_hoje,
        "ocorrencias_mes": ocorrencias_mes,
        "top_alunos": [{"nome": n, "total": t} for n, t in top_alunos],
        "top_familias": [{"nome": n, "total": t} for n, t in top_familias],
    })

# ------------------------------------------------------------------------------#
# Turmas / Alunos / Responsáveis
# ------------------------------------------------------------------------------#

@app.route("/turmas", methods=["GET", "POST"])
@login_required
def turmas():
    if request.method == "POST":
        nome = request.form.get("nome", "").strip()
        turno = request.form.get("turno", "")
        if not nome or turno not in TURNOS:
            flash("Informe nome e turno válidos.", "warning")
        else:
            t = Turma(nome=nome, turno=turno)
            db.session.add(t)
            db.session.commit()
            flash("Turma cadastrada.", "success")
        return redirect(url_for("turmas"))
    turmas = Turma.query.order_by(Turma.turno, Turma.nome).all()
    return render_template("turmas.html", turmas=turmas, turnos=TURNOS)

@app.post("/turmas/<int:turma_id>/excluir")
@login_required
def excluir_turma(turma_id):
    t = Turma.query.get_or_404(turma_id)
    db.session.delete(t)
    db.session.commit()
    flash("Turma excluída.", "info")
    return redirect(url_for("turmas"))

@app.route("/alunos", methods=["GET", "POST"])
@login_required
def alunos():
    turmas = Turma.query.order_by(Turma.turno, Turma.nome).all()
    if request.method == "POST":
        turno = request.form.get("turno", "")
        turma_id = request.form.get("turma_id", type=int)
        nomes_linhas = request.form.get("alunos_multiplos", "").splitlines()
        count = 0
        for linha in nomes_linhas:
            nome = linha.strip()
            if nome:
                a = Aluno(nome=nome, turno=turno, turma_id=turma_id)
                db.session.add(a)
                count += 1
        db.session.commit()
        flash(f"{count} aluno(s) cadastrados.", "success")
        return redirect(url_for("alunos"))
    alunos = Aluno.query.order_by(Aluno.nome).all()
    return render_template("alunos.html", turmas=turmas, alunos=alunos, turnos=TURNOS)

@app.route("/responsaveis", methods=["GET", "POST"])
@login_required
def responsaveis():
    if request.method == "POST":
        nome = request.form.get("nome", "").strip()
        parentesco = request.form.get("parentesco", "")
        telefone1 = request.form.get("telefone1", "")
        telefone2 = request.form.get("telefone2", "")
        email = request.form.get("email", "")
        if not nome:
            flash("Informe o nome do responsável.", "warning")
        else:
            r = Responsavel(nome=nome, parentesco=parentesco, telefone1=telefone1, telefone2=telefone2, email=email)
            db.session.add(r)
            db.session.commit()
            flash("Responsável cadastrado.", "success")
        return redirect(url_for("responsaveis"))
    responsaveis = Responsavel.query.order_by(Responsavel.nome).all()
    alunos = Aluno.query.order_by(Aluno.nome).all()
    return render_template("responsaveis.html", responsaveis=responsaveis, alunos=alunos)

@app.post("/vincular_responsavel")
@login_required
def vincular_responsavel():
    aluno_id = request.form.get("aluno_id", type=int)
    responsavel_id = request.form.get("responsavel_id", type=int)
    principal = request.form.get("principal") == "on"
    if not aluno_id or not responsavel_id:
        flash("Selecione aluno e responsável.", "warning")
        return redirect(url_for("responsaveis"))
    if not AlunoResponsavel.query.filter_by(aluno_id=aluno_id, responsavel_id=responsavel_id).first():
        v = AlunoResponsavel(aluno_id=aluno_id, responsavel_id=responsavel_id, principal=principal)
        db.session.add(v)
        db.session.commit()
    flash("Vínculo salvo.", "success")
    return redirect(url_for("responsaveis"))

# APIs para selects dinâmicos
@app.get("/api/turmas")
@login_required
def api_turmas():
    turno = request.args.get("turno")
    q = Turma.query
    if turno in TURNOS:
        q = q.filter(Turma.turno == turno)
    turmas = q.order_by(Turma.nome).all()
    return jsonify([{"id": t.id, "nome": t.nome, "turno": t.turno} for t in turmas])

@app.get("/api/alunos")
@login_required
def api_alunos():
    turma_id = request.args.get("turma_id", type=int)
    q = Aluno.query
    if turma_id:
        q = q.filter(Aluno.turma_id == turma_id)
    alunos = q.order_by(Aluno.nome).all()
    return jsonify([{"id": a.id, "nome": a.nome} for a in alunos])

@app.get("/api/responsaveis")
@login_required
def api_responsaveis():
    aluno_id = request.args.get("aluno_id", type=int)
    out = []
    if aluno_id:
        vincs = AlunoResponsavel.query.filter_by(aluno_id=aluno_id).all()
        for v in vincs:
            r = v.responsavel
            out.append({"id": r.id, "nome": r.nome, "principal": bool(v.principal)})
    else:
        rs = Responsavel.query.order_by(Responsavel.nome).all()
        out = [{"id": r.id, "nome": r.nome} for r in rs]
    return jsonify(out)

# ------------------------------------------------------------------------------#
# API: verificação de protocolo (dinâmica no formulário)
# ------------------------------------------------------------------------------#
@app.get("/api/check_protocolo")
@login_required
def api_check_protocolo():
    codigo = (request.args.get("protocolo") or "").strip()
    if not codigo:
        return jsonify({"ok": False, "msg": "Informe um protocolo."}), 400
    existe = db.session.query(db.exists().where(Atendimento.protocolo == codigo)).scalar()
    return jsonify({"ok": not existe, "exists": bool(existe)})

# ------------------------------------------------------------------------------#
# Atendimentos
# ------------------------------------------------------------------------------#

@app.route("/atendimentos/novo", methods=["GET"])
@login_required
def atendimento_form():
    turmas = Turma.query.order_by(Turma.turno, Turma.nome).all()
    return render_template("atendimentos/form.html", turmas=turmas, turnos=TURNOS)

@app.route("/atendimentos", methods=["POST"])
@login_required
def atendimento_create():
    turma_id = request.form.get("turma_id", type=int)
    aluno_id = request.form.get("aluno_id", type=int)
    responsavel_id = request.form.get("responsavel_id", type=int)
    envolve_professor = request.form.get("envolve_professor") == "on"
    professor_nome = request.form.get("professor_nome", "").strip() or None

    protocolo = (request.form.get("protocolo") or "").strip() or None  # opcional

    data_atendimento = request.form.get("data_atendimento")
    hora_atendimento = request.form.get("hora_atendimento")
    assunto = request.form.get("assunto", "").strip() or None
    relato = request.form.get("relato", "").strip()
    combinados = request.form.get("combinados", "").strip() or None

    retorno_previsto = request.form.get("retorno_previsto") == "on"
    retorno_em_str = request.form.get("retorno_em")
    reuniao_agendada = request.form.get("reuniao_agendada") == "on"
    reuniao_data_str = request.form.get("reuniao_data")

    if not (turma_id and aluno_id and data_atendimento and relato):
        flash("Preencha os campos obrigatórios.", "warning")
        return redirect(url_for("atendimento_form"))

    # Validação de protocolo (se informado)
    if protocolo:
        exists = db.session.query(db.exists().where(Atendimento.protocolo == protocolo)).scalar()
        if exists:
            flash(f"Já existe um atendimento com o protocolo “{protocolo}”. Use outro código.", "danger")
            return redirect(url_for("atendimento_form"))

    dt_data = datetime.strptime(data_atendimento, "%Y-%m-%d").date()
    tm_hora = datetime.strptime(hora_atendimento, "%H:%M").time() if hora_atendimento else None
    dt_retorno = datetime.strptime(retorno_em_str, "%Y-%m-%dT%H:%M") if (retorno_previsto and retorno_em_str) else None
    dt_reuniao = datetime.strptime(reuniao_data_str, "%Y-%m-%dT%H:%M") if (reuniao_agendada and reuniao_data_str) else None

    a = Atendimento(
        protocolo=protocolo,
        turma_id=turma_id,
        aluno_id=aluno_id,
        responsavel_id=responsavel_id,
        envolve_professor=envolve_professor,
        professor_nome=professor_nome,
        data_atendimento=dt_data,
        hora_atendimento=tm_hora,
        assunto=assunto,
        relato=relato,
        combinados=combinados,
        retorno_previsto=retorno_previsto,
        retorno_em=dt_retorno,
        reuniao_agendada=reuniao_agendada,
        reuniao_data=dt_reuniao,
        atendido_por_user_id=current_user.id,
        atendido_por_papel=current_user.role
    )
    db.session.add(a)
    db.session.add(AuditLog(user_id=current_user.id, acao="CREATE", obj_tipo="Atendimento", obj_id=0))
    db.session.commit()
    flash("Atendimento registrado com sucesso.", "success")
    return redirect(url_for("atendimento_view", atendimento_id=a.id))

@app.route("/atendimentos/<int:atendimento_id>")
@login_required
def atendimento_view(atendimento_id):
    a = Atendimento.query.get_or_404(atendimento_id)
    return render_template("atendimentos/view.html", a=a)

@app.get("/atendimentos/<int:atendimento_id>/docx")
@login_required
def atendimento_docx(atendimento_id):
    a = Atendimento.query.get_or_404(atendimento_id)
    doc = _docx_ata_atendimento(a)
    buffer = BytesIO()
    doc.save(buffer)
    buffer.seek(0)
    proto = f"{a.protocolo}_" if a.protocolo else ""
    fname = f"ata_{proto}{a.aluno.nome}_{a.data_atendimento.strftime('%Y%m%d')}.docx"
    db.session.add(AuditLog(user_id=current_user.id, acao="DOWNLOAD_DOCX", obj_tipo="Atendimento", obj_id=a.id))
    db.session.commit()
    return send_file(buffer, as_attachment=True, download_name=fname,
                     mimetype="application/vnd.openxmlformats-officedocument.wordprocessingml.document")

# ------------------------------------------------------------------------------#
# Ocorrências
# ------------------------------------------------------------------------------#

@app.route("/ocorrencias/novo", methods=["GET"])
@login_required
def ocorrencia_form():
    turmas = Turma.query.order_by(Turma.turno, Turma.nome).all()
    return render_template("ocorrencias/form.html", turmas=turmas, turnos=TURNOS)

@app.route("/ocorrencias", methods=["POST"])
@login_required
def ocorrencia_create():
    turma_id = request.form.get("turma_id", type=int)
    aluno_id = request.form.get("aluno_id", type=int)
    descricao = request.form.get("descricao", "").strip()
    medidas = request.form.get("medidas", "").strip() or None

    data_d = request.form.get("data_ocorrencia")
    hora_h = request.form.get("hora_ocorrencia")

    if not (turma_id and aluno_id and descricao):
        flash("Preencha os campos obrigatórios.", "warning")
        return redirect(url_for("ocorrencia_form"))

    if data_d:
        dt = datetime.strptime(f"{data_d} {hora_h or '00:00'}", "%Y-%m-%d %H:%M")
    else:
        dt = datetime.now()

    o = Ocorrencia(
        turma_id=turma_id,
        aluno_id=aluno_id,
        descricao=descricao,
        medidas=medidas,
        data_registro=dt,
        registrado_por_user_id=current_user.id,
        registrado_por_papel=current_user.role
    )
    db.session.add(o)
    db.session.add(AuditLog(user_id=current_user.id, acao="CREATE", obj_tipo="Ocorrencia", obj_id=0))
    db.session.commit()
    flash("Ocorrência registrada.", "success")
    return redirect(url_for("ocorrencia_view", ocorrencia_id=o.id))

@app.route("/ocorrencias/<int:ocorrencia_id>")
@login_required
def ocorrencia_view(ocorrencia_id):
    o = Ocorrencia.query.get_or_404(ocorrencia_id)
    return render_template("ocorrencias/view.html", o=o)

@app.get("/ocorrencias/<int:ocorrencia_id>/docx")
@login_required
def ocorrencia_docx(ocorrencia_id):
    o = Ocorrencia.query.get_or_404(ocorrencia_id)
    doc = _docx_registro_ocorrencia(o)
    buffer = BytesIO()
    doc.save(buffer)
    buffer.seek(0)
    fname = f"ocorrencia_{o.aluno.nome}_{o.data_registro.strftime('%Y%m%d_%H%M')}.docx"
    db.session.add(AuditLog(user_id=current_user.id, acao="DOWNLOAD_DOCX", obj_tipo="Ocorrencia", obj_id=o.id))
    db.session.commit()
    return send_file(buffer, as_attachment=True, download_name=fname,
                     mimetype="application/vnd.openxmlformats-officedocument.wordprocessingml.document")

# ------------------------------------------------------------------------------#
# Convocações
# ------------------------------------------------------------------------------#

@app.route("/convocacoes/nova", methods=["GET"])
@login_required
def convocacao_form():
    turmas = Turma.query.order_by(Turma.turno, Turma.nome).all()
    return render_template("convocacoes/form.html", turmas=turmas, turnos=TURNOS, statuses=CONVOC_STATUS)

@app.route("/convocacoes", methods=["POST"])
@login_required
def convocacao_create():
    turma_id = request.form.get("turma_id", type=int)
    aluno_id = request.form.get("aluno_id", type=int)
    responsavel_id = request.form.get("responsavel_id", type=int)
    motivo = request.form.get("motivo", "").strip()
    datahora_str = request.form.get("datahora")
    canal_contato = request.form.get("canal_contato", "").strip() or None

    if not (turma_id and aluno_id and responsavel_id and motivo and datahora_str):
        flash("Preencha todos os campos obrigatórios.", "warning")
        return redirect(url_for("convocacao_form"))

    datahora = datetime.strptime(datahora_str, "%Y-%m-%dT%H:%M")
    c = Convocacao(
        turma_id=turma_id,
        aluno_id=aluno_id,
        responsavel_id=responsavel_id,
        motivo=motivo,
        datahora=datahora,
        canal_contato=canal_contato,
        status="ENVIADA",
        criado_por_user_id=current_user.id,
        criado_por_papel=current_user.role
    )
    db.session.add(c)
    db.session.add(AuditLog(user_id=current_user.id, acao="CREATE", obj_tipo="Convocacao", obj_id=0))
    db.session.commit()
    flash("Convocação criada.", "success")
    return redirect(url_for("convocacao_view", convocacao_id=c.id))

@app.route("/convocacoes/<int:convocacao_id>")
@login_required
def convocacao_view(convocacao_id):
    c = Convocacao.query.get_or_404(convocacao_id)
    return render_template("convocacoes/view.html", c=c, statuses=CONVOC_STATUS)

@app.post("/convocacoes/<int:convocacao_id>/status")
@login_required
def convocacao_status(convocacao_id):
    c = Convocacao.query.get_or_404(convocacao_id)
    status = request.form.get("status")
    confirmada_por = request.form.get("confirmada_por", "").strip() or None
    observacoes = request.form.get("observacoes", "").strip() or None
    if status not in CONVOC_STATUS:
        flash("Status inválido.", "danger")
        return redirect(url_for("convocacao_view", convocacao_id=convocacao_id))
    c.status = status
    c.confirmada_por = confirmada_por
    c.observacoes = observacoes
    db.session.commit()
    flash("Status atualizado.", "success")
    return redirect(url_for("convocacao_view", convocacao_id=convocacao_id))

@app.get("/convocacoes/agenda")
@login_required
def convocacao_agenda():
    hoje = date.today()
    proximas = Convocacao.query.filter(
        Convocacao.datahora >= datetime(hoje.year, hoje.month, hoje.day)
    ).order_by(Convocacao.datahora.asc()).limit(100).all()
    return render_template("convocacoes/agenda.html", proximas=proximas, statuses=CONVOC_STATUS)

# ------------------------------------------------------------------------------#
# Exclusões (UI simples + execução)
# ------------------------------------------------------------------------------#

EXCATEGORIAS = (
    "ATENDIMENTO",
    "OCORRENCIA",
    "CONVOCACAO",
    "ALUNO",
    "TURMA",
    "RESPONSAVEL",
    "USUARIO",
)

def _count_relacoes_aluno(aluno_id: int) -> Dict[str, int]:
    return {
        "atend": Atendimento.query.filter_by(aluno_id=aluno_id).count(),
        "ocorr": Ocorrencia.query.filter_by(aluno_id=aluno_id).count(),
        "conv":  Convocacao.query.filter_by(aluno_id=aluno_id).count(),
        "vinc":  AlunoResponsavel.query.filter_by(aluno_id=aluno_id).count(),
    }

def _count_relacoes_turma(turma_id: int) -> Dict[str, int]:
    alunos = Aluno.query.filter_by(turma_id=turma_id).all()
    a_ids = [a.id for a in alunos]
    return {
        "alunos": len(a_ids),
        "atend": Atendimento.query.filter(Atendimento.turma_id == turma_id).count(),
        "ocorr": Ocorrencia.query.filter(Ocorrencia.turma_id == turma_id).count(),
        "conv":  Convocacao.query.filter(Convocacao.turma_id == turma_id).count(),
    }

def _count_relacoes_responsavel(resp_id: int) -> Dict[str, int]:
    return {
        "vinc": AlunoResponsavel.query.filter_by(responsavel_id=resp_id).count(),
        "atend_com_resp": Atendimento.query.filter_by(responsavel_id=resp_id).count(),
    }

def require_moderator_if_user_delete(categoria: str):
    if categoria == "USUARIO":
        if not current_user.is_authenticated or current_user.role != "MODERADOR":
            abort(403)

@app.get("/excluir")
@login_required
def excluir_ui():
    """Tela simples: escolhe categoria + ID. Mostra resumo do item (quando possível)."""
    cat = request.args.get("categoria", "", type=str).upper()
    item_id = request.args.get("id", type=int)
    resumo = None
    rels = None

    if cat in EXCATEGORIAS and item_id:
        if cat == "ATENDIMENTO":
            obj = Atendimento.query.get(item_id)
            if obj: resumo = {"aluno": obj.aluno.nome, "data": obj.data_atendimento.isoformat(), "protocolo": obj.protocolo}
        elif cat == "OCORRENCIA":
            obj = Ocorrencia.query.get(item_id)
            if obj: resumo = {"aluno": obj.aluno.nome, "data": obj.data_registro.isoformat(), "trecho": (obj.descricao or "")[:120]}
        elif cat == "CONVOCACAO":
            obj = Convocacao.query.get(item_id)
            if obj: resumo = {"aluno": obj.aluno.nome, "data": obj.datahora.isoformat(), "status": obj.status}
        elif cat == "ALUNO":
            obj = Aluno.query.options(load_only(Aluno.id, Aluno.nome)).get(item_id)
            if obj:
                resumo = {"nome": obj.nome}
                rels = _count_relacoes_aluno(item_id)
        elif cat == "TURMA":
            obj = Turma.query.get(item_id)
            if obj:
                resumo = {"nome": obj.nome, "turno": obj.turno}
                rels = _count_relacoes_turma(item_id)
        elif cat == "RESPONSAVEL":
            obj = Responsavel.query.get(item_id)
            if obj:
                resumo = {"nome": obj.nome, "contato": obj.telefone1 or obj.email or ""}
                rels = _count_relacoes_responsavel(item_id)
        elif cat == "USUARIO":
            obj = User.query.get(item_id)
            if obj:
                resumo = {"username": obj.username, "role": obj.role}
                rels = {
                    "atend_aut": Atendimento.query.filter_by(atendido_por_user_id=item_id).count(),
                    "ocorr_aut": Ocorrencia.query.filter_by(registrado_por_user_id=item_id).count(),
                    "conv_aut":  Convocacao.query.filter_by(criado_por_user_id=item_id).count(),
                }

    return render_template("excluir.html", categorias=EXCATEGORIAS, cat=cat, item_id=item_id, resumo=resumo, rels=rels)

@app.post("/excluir")
@login_required
def excluir_exec():
    categoria = (request.form.get("categoria") or "").upper()
    item_id = request.form.get("id", type=int)
    apagar_relacionados = request.form.get("apagar_relacionados") == "on"

    if categoria not in EXCATEGORIAS or not item_id:
        flash("Informe a categoria e o ID.", "warning")
        return redirect(url_for("excluir_ui"))

    require_moderator_if_user_delete(categoria)

    try:
        if categoria == "ATENDIMENTO":
            obj = Atendimento.query.get_or_404(item_id)
            db.session.delete(obj)
            db.session.add(AuditLog(user_id=current_user.id, acao="DELETE", obj_tipo="Atendimento", obj_id=item_id))

        elif categoria == "OCORRENCIA":
            obj = Ocorrencia.query.get_or_404(item_id)
            db.session.delete(obj)
            db.session.add(AuditLog(user_id=current_user.id, acao="DELETE", obj_tipo="Ocorrencia", obj_id=item_id))

        elif categoria == "CONVOCACAO":
            obj = Convocacao.query.get_or_404(item_id)
            db.session.delete(obj)
            db.session.add(AuditLog(user_id=current_user.id, acao="DELETE", obj_tipo="Convocacao", obj_id=item_id))

        elif categoria == "ALUNO":
            a = Aluno.query.get_or_404(item_id)
            rel = _count_relacoes_aluno(a.id)
            tem_rel = any(rel.values())
            if tem_rel and not apagar_relacionados:
                flash("Este aluno possui registros vinculados. Marque 'apagar relacionados' para remover tudo.", "danger")
                return redirect(url_for("excluir_ui", categoria=categoria, id=item_id))
            # apagar em cascata
            Atendimento.query.filter_by(aluno_id=a.id).delete(synchronize_session=False)
            Ocorrencia.query.filter_by(aluno_id=a.id).delete(synchronize_session=False)
            Convocacao.query.filter_by(aluno_id=a.id).delete(synchronize_session=False)
            AlunoResponsavel.query.filter_by(aluno_id=a.id).delete(synchronize_session=False)
            db.session.delete(a)
            db.session.add(AuditLog(user_id=current_user.id, acao="DELETE", obj_tipo="Aluno", obj_id=item_id))

        elif categoria == "TURMA":
            t = Turma.query.get_or_404(item_id)
            rel = _count_relacoes_turma(t.id)
            tem_rel = any(rel.values())
            if tem_rel and not apagar_relacionados:
                flash("Esta turma possui itens relacionados. Marque 'apagar relacionados' para remover tudo.", "danger")
                return redirect(url_for("excluir_ui", categoria=categoria, id=item_id))
            # apagar registros por turma
            Atendimento.query.filter_by(turma_id=t.id).delete(synchronize_session=False)
            Ocorrencia.query.filter_by(turma_id=t.id).delete(synchronize_session=False)
            Convocacao.query.filter_by(turma_id=t.id).delete(synchronize_session=False)
            # alunos da turma e seus vínculos/registros
            alunos = Aluno.query.filter_by(turma_id=t.id).all()
            for a in alunos:
                Atendimento.query.filter_by(aluno_id=a.id).delete(synchronize_session=False)
                Ocorrencia.query.filter_by(aluno_id=a.id).delete(synchronize_session=False)
                Convocacao.query.filter_by(aluno_id=a.id).delete(synchronize_session=False)
                AlunoResponsavel.query.filter_by(aluno_id=a.id).delete(synchronize_session=False)
                db.session.delete(a)
            db.session.delete(t)
            db.session.add(AuditLog(user_id=current_user.id, acao="DELETE", obj_tipo="Turma", obj_id=item_id))

        elif categoria == "RESPONSAVEL":
            r = Responsavel.query.get_or_404(item_id)
            # apaga vínculos
            AlunoResponsavel.query.filter_by(responsavel_id=r.id).delete(synchronize_session=False)
            # limpa referência nos atendimentos (mantém histórico)
            Atendimento.query.filter_by(responsavel_id=r.id).update({"responsavel_id": None}, synchronize_session=False)
            db.session.delete(r)
            db.session.add(AuditLog(user_id=current_user.id, acao="DELETE", obj_tipo="Responsavel", obj_id=item_id))

        elif categoria == "USUARIO":
            u = User.query.get_or_404(item_id)
            if u.username.upper() == "SAVIO" or u.id == current_user.id:
                flash("Não é permitido excluir este usuário.", "danger")
                return redirect(url_for("excluir_ui", categoria=categoria, id=item_id))
            rels = {
                "atend": Atendimento.query.filter_by(atendido_por_user_id=u.id).count(),
                "ocorr": Ocorrencia.query.filter_by(registrado_por_user_id=u.id).count(),
                "conv":  Convocacao.query.filter_by(criado_por_user_id=u.id).count(),
            }
            if any(rels.values()):
                flash("Este usuário possui registros autorados; exclusão bloqueada para preservar o histórico.", "danger")
                return redirect(url_for("excluir_ui", categoria=categoria, id=item_id))
            db.session.delete(u)
            db.session.add(AuditLog(user_id=current_user.id, acao="DELETE", obj_tipo="User", obj_id=item_id))

        db.session.commit()
        flash("Exclusão realizada com sucesso.", "success")
    except Exception as e:
        db.session.rollback()
        flash(f"Não foi possível excluir: {e}", "danger")

    return redirect(url_for("excluir_ui"))

# ------------------------------------------------------------------------------#
# Histórico unificado + Filtro dinâmico
# ------------------------------------------------------------------------------#

def _parse_date(s: Optional[str]) -> Optional[date]:
    try:
        return datetime.strptime(s, "%Y-%m-%d").date() if s else None
    except Exception:
        return None

def _parse_datetime(s: Optional[str]) -> Optional[datetime]:
    try:
        return datetime.strptime(s, "%Y-%m-%dT%H:%M") if s else None
    except Exception:
        return None

@app.get("/registros")
@login_required
def registros_list():
    filtro_tipo = request.args.get("tipo")
    aluno_id = request.args.get("aluno_id", type=int)
    turma_id = request.args.get("turma_id", type=int)
    responsavel_nome = request.args.get("responsavel", "", type=str).strip() or None
    autor_id = request.args.get("autor_id", type=int)
    perfil = request.args.get("perfil", "", type=str).strip() or None
    turno = request.args.get("turno", "", type=str).strip() or None
    data_de = _parse_date(request.args.get("data_de"))
    data_ate = _parse_date(request.args.get("data_ate"))
    q = request.args.get("q", "", type=str).strip() or None

    page = max(request.args.get("page", 1, type=int), 1)
    per_page = min(max(request.args.get("per_page", 20, type=int), 5), 100)

    registros: List[Dict[str, Any]] = []

    def include_turno(base_query, model_turma_field):
        if turno in TURNOS:
            base_query = base_query.join(Turma, model_turma_field == Turma.id).filter(Turma.turno == turno)
        return base_query

    # ATENDIMENTOS
    if not filtro_tipo or filtro_tipo == "atendimento":
        qa = Atendimento.query
        if aluno_id:
            qa = qa.filter(Atendimento.aluno_id == aluno_id)
        if turma_id:
            qa = qa.filter(Atendimento.turma_id == turma_id)
        if autor_id:
            qa = qa.filter(Atendimento.atendido_por_user_id == autor_id)
        if perfil and perfil in ROLES:
            qa = qa.filter(Atendimento.atendido_por_papel == perfil)
        qa = include_turno(qa, Atendimento.turma_id)

        if data_de:
            qa = qa.filter(Atendimento.data_atendimento >= data_de)
        if data_ate:
            qa = qa.filter(Atendimento.data_atendimento <= data_ate)

        if responsavel_nome:
            qa = qa.join(Responsavel, isouter=True).filter(Responsavel.nome.ilike(f"%{responsavel_nome}%"))

        if q:
            qa = qa.filter(
                db.or_(
                    Atendimento.assunto.ilike(f"%{q}%"),
                    Atendimento.relato.ilike(f"%{q}%"),
                    Atendimento.combinados.ilike(f"%{q}%"),
                    Atendimento.professor_nome.ilike(f"%{q}%"),
                    Atendimento.protocolo.ilike(f"%{q}%"),
                )
            )

        for a in qa.order_by(Atendimento.criado_em.desc()).all():
            principal_dt = datetime.combine(a.data_atendimento, a.hora_atendimento or time(0, 0))
            registros.append({
                "tipo": "atendimento",
                "id": a.id,
                "aluno": a.aluno.nome,
                "turma": a.turma.nome,
                "turno": a.turma.turno,
                "responsavel": a.responsavel.nome if a.responsavel else None,
                "autor": a.autor.username,
                "perfil": a.atendido_por_papel,
                "data": principal_dt,
                "assunto": (a.assunto or "Atendimento") + (f" · Protocolo: {a.protocolo}" if a.protocolo else ""),
                "texto": (a.relato or "")[:300],
                "url": url_for("atendimento_view", atendimento_id=a.id),
                "docx": url_for("atendimento_docx", atendimento_id=a.id),
            })

    # OCORRÊNCIAS
    if not filtro_tipo or filtro_tipo == "ocorrencia":
        qo = Ocorrencia.query
        if aluno_id:
            qo = qo.filter(Ocorrencia.aluno_id == aluno_id)
        if turma_id:
            qo = qo.filter(Ocorrencia.turma_id == turma_id)
        if autor_id:
            qo = qo.filter(Ocorrencia.registrado_por_user_id == autor_id)
        if perfil and perfil in ROLES:
            qo = qo.filter(Ocorrencia.registrado_por_papel == perfil)
        qo = include_turno(qo, Ocorrencia.turma_id)

        if data_de:
            qo = qo.filter(db.func.date(Ocorrencia.data_registro) >= data_de)
        if data_ate:
            qo = qo.filter(db.func.date(Ocorrencia.data_registro) <= data_ate)

        if q:
            qo = qo.filter(
                db.or_(
                    Ocorrencia.descricao.ilike(f"%{q}%"),
                    Ocorrencia.medidas.ilike(f"%{q}%"),
                )
            )

        for o in qo.order_by(Ocorrencia.data_registro.desc()).all():
            registros.append({
                "tipo": "ocorrencia",
                "id": o.id,
                "aluno": o.aluno.nome,
                "turma": o.turma.nome,
                "turno": o.turma.turno,
                "responsavel": None,
                "autor": o.autor.username,
                "perfil": o.registrado_por_papel,
                "data": o.data_registro,
                "assunto": "Ocorrência",
                "texto": (o.descricao or "")[:300],
                "url": url_for("ocorrencia_view", ocorrencia_id=o.id),
                "docx": url_for("ocorrencia_docx", ocorrencia_id=o.id),
            })

    # CONVOCAÇÕES
    if not filtro_tipo or filtro_tipo == "convocacao":
        qc = Convocacao.query
        if aluno_id:
            qc = qc.filter(Convocacao.aluno_id == aluno_id)
        if turma_id:
            qc = qc.filter(Convocacao.turma_id == turma_id)
        if autor_id:
            qc = qc.filter(Convocacao.criado_por_user_id == autor_id)
        if perfil and perfil in ROLES:
            qc = qc.filter(Convocacao.criado_por_papel == perfil)
        qc = include_turno(qc, Convocacao.turma_id)

        if data_de:
            qc = qc.filter(db.func.date(Convocacao.datahora) >= data_de)
        if data_ate:
            qc = qc.filter(db.func.date(Convocacao.datahora) <= data_ate)

        if responsavel_nome:
            qc = qc.join(Responsavel).filter(Responsavel.nome.ilike(f"%{responsavel_nome}%"))

        if q:
            qc = qc.filter(
                db.or_(
                    Convocacao.motivo.ilike(f"%{q}%"),
                    Convocacao.observacoes.ilike(f"%{q}%"),
                )
            )

        for c in qc.order_by(Convocacao.datahora.desc()).all():
            registros.append({
                "tipo": "convocacao",
                "id": c.id,
                "aluno": c.aluno.nome,
                "turma": c.turma.nome,
                "turno": c.turma.turno,
                "responsavel": c.responsavel.nome if c.responsavel else None,
                "autor": c.autor.username,
                "perfil": c.criado_por_papel,
                "data": c.datahora,
                "assunto": f"Convocação ({c.status})",
                "texto": (c.motivo or "")[:300],
                "url": url_for("convocacao_view", convocacao_id=c.id),
                "docx": None,
            })

    registros.sort(key=lambda r: r["data"], reverse=True)
    total = len(registros)
    start = (page - 1) * per_page
    end = start + per_page
    page_items = registros[start:end]

    return render_template(
        "registros_list.html",
        registros=page_items,
        total=total,
        page=page,
        per_page=per_page,
        roles=ROLES,
        turnos=TURNOS,
        filtros=dict(
            tipo=filtro_tipo, aluno_id=aluno_id, turma_id=turma_id, responsavel=responsavel_nome,
            autor_id=autor_id, perfil=perfil, turno=turno,
            data_de=request.args.get("data_de"), data_ate=request.args.get("data_ate"),
            q=q
        )
    )

# ------------------------------------------------------------------------------#
# Geração de DOCX
# ------------------------------------------------------------------------------#

def _add_header_with_logo(doc: Document, titulo: str):
    section = doc.sections[0]
    header = section.header
    table = header.add_table(rows=1, cols=2, width=Inches(6.5))
    row = table.rows[0]
    logo_path = os.path.join(app.static_folder, "img", "logo.jpg")
    try:
        row.cells[0].paragraphs[0].add_run().add_picture(logo_path, width=Inches(1.0))
    except Exception:
        row.cells[0].text = "CEF 07"
    p = row.cells[1].paragraphs[0]
    run = p.add_run(titulo)
    run.font.size = Pt(14)
    run.bold = True

def _docx_ata_atendimento(a: Atendimento) -> Document:
    doc = Document()
    _add_header_with_logo(doc, "CEF 07 – Ata de Atendimento")
    doc.add_paragraph("")
    if a.protocolo:
        doc.add_paragraph(f"Protocolo: {a.protocolo}")
    doc.add_paragraph(f"Estudante: {a.aluno.nome}")
    doc.add_paragraph(f"Turma/Turno: {a.turma.nome} / {a.turma.turno}")
    if a.responsavel:
        doc.add_paragraph(f"Responsável: {a.responsavel.nome}")
    if a.envolve_professor and a.professor_nome:
        doc.add_paragraph(f"Professor(a) envolvido(a): {a.professor_nome}")
    if a.assunto:
        doc.add_paragraph(f"Assunto: {a.assunto}")
    dt = datetime.combine(a.data_atendimento, a.hora_atendimento or time(0, 0))
    doc.add_paragraph(f"Data/Hora do atendimento: {dt.strftime('%d/%m/%Y %H:%M')}")
    doc.add_paragraph("")
    doc.add_paragraph("Relato:")
    doc.add_paragraph(a.relato or "", style=None)
    if a.combinados:
        doc.add_paragraph("")
        doc.add_paragraph("Combinados:")
        doc.add_paragraph(a.combinados, style=None)
    if a.retorno_previsto and a.retorno_em:
        doc.add_paragraph("")
        doc.add_paragraph(f"Retorno previsto em: {a.retorno_em.strftime('%d/%m/%Y %H:%M')}")
        doc.add_paragraph(f"Retorno realizado? {'Sim' if a.retorno_realizado else 'Não'}")
    if a.reuniao_agendada and a.reuniao_data:
        doc.add_paragraph("")
        doc.add_paragraph(f"Reunião agendada para: {a.reuniao_data.strftime('%d/%m/%Y %H:%M')}")
        doc.add_paragraph(f"Reunião realizada? {'Sim' if a.reuniao_realizada else 'Não'}")
    doc.add_paragraph("")
    doc.add_paragraph(f"Registro efetuado por: {a.autor.username} ({a.atendido_por_papel})")
    doc.add_paragraph(f"Gerado em: {datetime.now().strftime('%d/%m/%Y %H:%M')}")
    return doc

def _docx_registro_ocorrencia(o: Ocorrencia) -> Document:
    doc = Document()
    _add_header_with_logo(doc, "CEF 07 – Registro de Ocorrência")
    doc.add_paragraph("")
    doc.add_paragraph(f"Estudante: {o.aluno.nome}")
    doc.add_paragraph(f"Turma/Turno: {o.turma.nome} / {o.turma.turno}")
    doc.add_paragraph(f"Data/Hora do registro: {o.data_registro.strftime('%d/%m/%Y %H:%M')}")
    doc.add_paragraph("")
    doc.add_paragraph("Descrição:")
    doc.add_paragraph(o.descricao or "", style=None)
    if o.medidas:
        doc.add_paragraph("")
        doc.add_paragraph("Medidas/Encaminhamentos:")
        doc.add_paragraph(o.medidas, style=None)
    doc.add_paragraph("")
    doc.add_paragraph(f"Registrado por: {o.autor.username} ({o.registrado_por_papel})")
    doc.add_paragraph(f"Gerado em: {datetime.now().strftime('%d/%m/%Y %H:%M')}")
    return doc

# ------------------------------------------------------------------------------#
# Inicialização
# ------------------------------------------------------------------------------#

with app.app_context():
    db.create_all()
    # Fallback de migração simples para coluna protocolo única
    try:
        cols = [row[1] for row in db.session.execute(text("PRAGMA table_info('atendimento')")).fetchall()]
        if "protocolo" not in cols:
            db.session.execute(text("ALTER TABLE atendimento ADD COLUMN protocolo TEXT"))
            db.session.commit()
        # índice único (ignora se já existir)
        db.session.execute(text("CREATE UNIQUE INDEX IF NOT EXISTS ix_atendimento_protocolo_unique ON atendimento (protocolo)"))
        db.session.commit()
    except Exception as e:
        print("Aviso: não foi possível aplicar fallback de migração de 'protocolo':", e)

    ensure_moderator()

# ------------------------------------------------------------------------------#
# Execução local (opcional)
# ------------------------------------------------------------------------------#

if __name__ == "__main__":
    app.run(debug=True)

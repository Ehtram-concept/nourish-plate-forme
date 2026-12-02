import io
import json
import os
from datetime import datetime, date
from functools import wraps
from flask import (
    Flask, render_template, request, redirect, url_for,
    session, flash, send_file
)
from flask_sqlalchemy import SQLAlchemy
from werkzeug.security import generate_password_hash, check_password_hash
import openpyxl
from openpyxl.styles import Font, PatternFill

app = Flask(__name__)
app.config["SECRET_KEY"] = os.environ.get("SECRET_KEY", "nourish-platform-secret-2026")

database_url = os.environ.get("DATABASE_URL", "sqlite:///nourish_multiservices.db")
if database_url.startswith("postgres://"):
    database_url = database_url.replace("postgres://", "postgresql://", 1)

app.config["SQLALCHEMY_DATABASE_URI"] = database_url
app.config["SQLALCHEMY_TRACK_MODIFICATIONS"] = False

db = SQLAlchemy(app)

# ==================== MODELES BASE DE DONNEES ====================

class User(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    username = db.Column(db.String(80), unique=True, nullable=False)
    full_name = db.Column(db.String(120), nullable=False)
    password_hash = db.Column(db.String(255), nullable=False)
    role = db.Column(db.String(30), nullable=False, default="staff")  # admin ou staff
    created_at = db.Column(db.DateTime, default=datetime.now)


class ServicePrice(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    service_category = db.Column(db.String(100), nullable=False)
    sub_category = db.Column(db.String(100), nullable=False)
    option_name = db.Column(db.String(120), nullable=False)
    vehicle_type = db.Column(db.String(60), nullable=False, default="Standard")
    price = db.Column(db.Float, nullable=False, default=0.0)


class AppSetting(db.Model):
    key = db.Column(db.String(80), primary_key=True)
    value = db.Column(db.String(255), nullable=False)


class ServiceTransaction(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    receipt_number = db.Column(db.String(40), unique=True, nullable=False)
    service_category = db.Column(db.String(100), nullable=False)
    sub_category = db.Column(db.String(100), nullable=False)
    client_or_driver_name = db.Column(db.String(120), nullable=False)
    sex = db.Column(db.String(20), nullable=False)
    phone = db.Column(db.String(40), nullable=True)
    plate = db.Column(db.String(40), nullable=True)
    vehicle_color = db.Column(db.String(50), nullable=True)
    vehicle_type_or_model = db.Column(db.String(80), nullable=True)
    selected_options = db.Column(db.Text, nullable=False)
    visit_count = db.Column(db.Integer, default=1)
    subtotal = db.Column(db.Float, nullable=False)
    discount_percent = db.Column(db.Float, default=0.0)
    discount_amount = db.Column(db.Float, default=0.0)
    total_amount = db.Column(db.Float, nullable=False)
    staff_name = db.Column(db.String(120), nullable=False)
    created_at = db.Column(db.DateTime, default=datetime.now)


class CashExpense(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    amount = db.Column(db.Float, nullable=False)
    reason = db.Column(db.String(255), nullable=False)
    staff_name = db.Column(db.String(120), nullable=False)
    created_at = db.Column(db.DateTime, default=datetime.now)


class DepotProduct(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    name = db.Column(db.String(120), unique=True, nullable=False)
    unit = db.Column(db.String(40), nullable=False, default="Unité")
    quantity = db.Column(db.Float, nullable=False, default=0.0)
    min_threshold = db.Column(db.Float, nullable=False, default=5.0)
    updated_at = db.Column(db.DateTime, default=datetime.now)


class DepotMovement(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    product_name = db.Column(db.String(120), nullable=False)
    movement_type = db.Column(db.String(30), nullable=False)  # ENTREE ou SORTIE
    quantity = db.Column(db.Float, nullable=False)
    note = db.Column(db.String(255), nullable=True)
    staff_name = db.Column(db.String(120), nullable=False)
    created_at = db.Column(db.DateTime, default=datetime.now)


class ActivityLog(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    category = db.Column(db.String(50), nullable=False)  # CONNEXION, SERVICE, CAISSE, DEPOT, ADMIN
    action = db.Column(db.String(255), nullable=False)
    details = db.Column(db.Text, nullable=True)
    staff_name = db.Column(db.String(120), nullable=False)
    created_at = db.Column(db.DateTime, default=datetime.now)


# ==================== INITIALISATION DES DONNEES ====================

LOYALTY_SERVICES = {
    "CAR WASH",
    "PERSONALISATION DE VÉHICULE",
    "REPRODUCTION DE CLE AUTOMOBILE",
}


def log_activity(category, action, details="", staff_name=None):
    actor = staff_name or session.get("full_name", "Système")
    entry = ActivityLog(category=category, action=action, details=details, staff_name=actor)
    db.session.add(entry)
    db.session.commit()


def init_db():
    db.create_all()

    if not User.query.filter_by(username="admin").first():
        admin = User(
            username="admin",
            full_name="Administrateur Principal",
            password_hash=generate_password_hash("admin123"),
            role="admin",
        )
        db.session.add(admin)

    if not AppSetting.query.filter_by(key="loyalty_discount_percent").first():
        db.session.add(AppSetting(key="loyalty_discount_percent", value="20"))
    if not AppSetting.query.filter_by(key="currency").first():
        db.session.add(AppSetting(key="currency", value="FC"))

    if ServicePrice.query.count() == 0:
        default_prices = [
            # CAR WASH - Lavage Auto (prix selon type véhicule)
            ("CAR WASH", "Lavage Auto", "Lavage extérieur", "Berline / Petite voiture", 5000),
            ("CAR WASH", "Lavage Auto", "Lavage intérieur", "Berline / Petite voiture", 5000),
            ("CAR WASH", "Lavage Auto", "Lavage moteur", "Berline / Petite voiture", 7000),
            ("CAR WASH", "Lavage Auto", "Lavage intérieur complet", "Berline / Petite voiture", 10000),

            ("CAR WASH", "Lavage Auto", "Lavage extérieur", "SUV / 4x4 / Jeep", 8000),
            ("CAR WASH", "Lavage Auto", "Lavage intérieur", "SUV / 4x4 / Jeep", 8000),
            ("CAR WASH", "Lavage Auto", "Lavage moteur", "SUV / 4x4 / Jeep", 10000),
            ("CAR WASH", "Lavage Auto", "Lavage intérieur complet", "SUV / 4x4 / Jeep", 15000),

            ("CAR WASH", "Lavage Auto", "Lavage extérieur", "Bus / Camion / Utilitaire", 15000),
            ("CAR WASH", "Lavage Auto", "Lavage intérieur", "Bus / Camion / Utilitaire", 15000),
            ("CAR WASH", "Lavage Auto", "Lavage moteur", "Bus / Camion / Utilitaire", 20000),
            ("CAR WASH", "Lavage Auto", "Lavage intérieur complet", "Bus / Camion / Utilitaire", 25000),

            # CAR WASH - Autre Lavage
            ("CAR WASH", "Autre Lavage", "Nettoyage canapés", "Standard", 25000),
            ("CAR WASH", "Autre Lavage", "Nettoyage maison", "Standard", 50000),
            ("CAR WASH", "Autre Lavage", "Nettoyage bâtiment", "Standard", 100000),

            # PERSONALISATION DE VEHICULE
            ("PERSONALISATION DE VÉHICULE", "Personnalisation", "Rénovation siège", "Standard", 40000),
            ("PERSONALISATION DE VÉHICULE", "Personnalisation", "Rénovation plafond", "Standard", 35000),
            ("PERSONALISATION DE VÉHICULE", "Personnalisation", "Rénovation tableau de bord", "Standard", 30000),
            ("PERSONALISATION DE VÉHICULE", "Personnalisation", "Rénovation portière", "Standard", 25000),

            # SERVICE QUADO
            ("SERVICE QUADO", "Service", "Air", "Standard", 2000),
            ("SERVICE QUADO", "Service", "Réparation pneu", "Standard", 5000),
            ("SERVICE QUADO", "Service", "Changement pneu", "Standard", 10000),

            # REPRODUCTION DE CLE AUTOMOBILE
            ("REPRODUCTION DE CLE AUTOMOBILE", "Ateliers", "Double de clé", "Standard", 15000),
            ("REPRODUCTION DE CLE AUTOMOBILE", "Ateliers", "Programmation clé à puce", "Standard", 45000),
            ("REPRODUCTION DE CLE AUTOMOBILE", "Ateliers", "Réparation de télécommande", "Standard", 20000),
            ("REPRODUCTION DE CLE AUTOMOBILE", "Ateliers", "Ouverture de portière", "Standard", 25000),

            # ATELIER DE MENUISERIE
            ("ATELIER DE MENUISERIE", "Ateliers", "Porte", "Standard", 120000),
            ("ATELIER DE MENUISERIE", "Ateliers", "Table", "Standard", 90000),
            ("ATELIER DE MENUISERIE", "Ateliers", "Canapé", "Standard", 250000),
            ("ATELIER DE MENUISERIE", "Ateliers", "Garde-robe", "Standard", 220000),
            ("ATELIER DE MENUISERIE", "Ateliers", "Cuisine", "Standard", 350000),
            ("ATELIER DE MENUISERIE", "Ateliers", "Lit", "Standard", 180000),
            ("ATELIER DE MENUISERIE", "Ateliers", "Coiffeuse", "Standard", 110000),
            ("ATELIER DE MENUISERIE", "Ateliers", "Décoration TV", "Standard", 150000),

            # SALON DE COIFFURE - Homme
            ("SALON DE COIFFURE", "Homme", "Coiffure", "Standard", 5000),
            ("SALON DE COIFFURE", "Homme", "Barbe", "Standard", 3000),
            ("SALON DE COIFFURE", "Homme", "Soins de visage", "Standard", 8000),

            # SALON DE COIFFURE - Femme
            ("SALON DE COIFFURE", "Femme", "Coiffure", "Standard", 15000),
            ("SALON DE COIFFURE", "Femme", "Pose perruque", "Standard", 20000),
            ("SALON DE COIFFURE", "Femme", "Maquillage", "Standard", 15000),
            ("SALON DE COIFFURE", "Femme", "Pédicure", "Standard", 10000),
            ("SALON DE COIFFURE", "Femme", "Manucure", "Standard", 8000),
            ("SALON DE COIFFURE", "Femme", "Soins capillaires", "Standard", 12000),
        ]
        for cat, sub, opt, vtype, pr in default_prices:
            db.session.add(ServicePrice(
                service_category=cat, sub_category=sub,
                option_name=opt, vehicle_type=vtype, price=pr
            ))

    db.session.commit()


def login_required(f):
    @wraps(f)
    def decorated(*args, **kwargs):
        if "user_id" not in session:
            return redirect(url_for("login"))
        return f(*args, **kwargs)
    return decorated


def get_currency():
    s = AppSetting.query.filter_by(key="currency").first()
    return s.value if s else "FC"


def get_loyalty_discount():
    s = AppSetting.query.filter_by(key="loyalty_discount_percent").first()
    return float(s.value) if s else 20.0


# ==================== ROUTES ====================

@app.route("/", methods=["GET", "POST"])
@app.route("/login", methods=["GET", "POST"])
def login():
    if "user_id" in session:
        return redirect(url_for("home"))

    if request.method == "POST":
        username = request.form.get("username", "").strip()
        password = request.form.get("password", "")
        user = User.query.filter_by(username=username).first()

        if user and check_password_hash(user.password_hash, password):
            session["user_id"] = user.id
            session["username"] = user.username
            session["full_name"] = user.full_name
            session["role"] = user.role
            session["login_time"] = datetime.now().strftime("%d/%m/%Y %H:%M:%S")
            log_activity("CONNEXION", f"Connexion de {user.full_name} ({user.username})", "Session démarrée", user.full_name)
            return redirect(url_for("home"))

        flash("Identifiant ou mot de passe incorrect.", "error")

    return render_template("login.html")


@app.route("/logout")
@login_required
def logout():
    name = session.get("full_name", "Utilisateur")
    log_activity("CONNEXION", f"Déconnexion de {name}", "Session fermée", name)
    session.clear()
    return redirect(url_for("login"))


@app.route("/home")
@login_required
def home():
    return render_template("home.html")


@app.route("/dashboard")
@login_required
def dashboard():
    today_start = datetime.combine(date.today(), datetime.min.time())
    currency = get_currency()

    services_list = [
        "CAR WASH",
        "PERSONALISATION DE VÉHICULE",
        "REPRODUCTION DE CLE AUTOMOBILE",
        "SERVICE QUADO",
        "ATELIER DE MENUISERIE",
        "SALON DE COIFFURE",
    ]

    service_totals = []
    service_today = []
    for srv in services_list:
        tot = db.session.query(db.func.sum(ServiceTransaction.total_amount)).filter_by(service_category=srv).scalar() or 0.0
        tod = db.session.query(db.func.sum(ServiceTransaction.total_amount)).filter(
            ServiceTransaction.service_category == srv,
            ServiceTransaction.created_at >= today_start
        ).scalar() or 0.0
        service_totals.append(tot)
        service_today.append(tod)

    total_in = db.session.query(db.func.sum(ServiceTransaction.total_amount)).scalar() or 0.0
    total_out = db.session.query(db.func.sum(CashExpense.amount)).scalar() or 0.0
    net_cash = total_in - total_out

    today_in = db.session.query(db.func.sum(ServiceTransaction.total_amount)).filter(ServiceTransaction.created_at >= today_start).scalar() or 0.0
    today_out = db.session.query(db.func.sum(CashExpense.amount)).filter(CashExpense.created_at >= today_start).scalar() or 0.0

    low_stock_products = DepotProduct.query.filter(DepotProduct.quantity <= DepotProduct.min_threshold).all()
    recent_logs = ActivityLog.query.order_by(ActivityLog.created_at.desc()).limit(15).all()
    recent_expenses = CashExpense.query.order_by(CashExpense.created_at.desc()).limit(6).all()
    recent_depot = DepotMovement.query.order_by(DepotMovement.created_at.desc()).limit(6).all()

    return render_template(
        "dashboard.html",
        currency=currency,
        services_list=services_list,
        service_totals=json.dumps(service_totals),
        service_today=json.dumps(service_today),
        total_in=total_in,
        total_out=total_out,
        net_cash=net_cash,
        today_in=today_in,
        today_out=today_out,
        low_stock_count=len(low_stock_products),
        recent_logs=recent_logs,
        recent_expenses=recent_expenses,
        recent_depot=recent_depot,
    )


@app.route("/services", methods=["GET", "POST"])
@login_required
def services():
    currency = get_currency()
    discount_pct = get_loyalty_discount()
    prices = ServicePrice.query.all()

    price_map = {}
    for p in prices:
        key = f"{p.service_category}|{p.sub_category}|{p.vehicle_type}|{p.option_name}"
        price_map[key] = p.price

    if request.method == "POST":
        service_category = request.form.get("service_category", "").strip()
        sub_category = request.form.get("sub_category", "").strip()
        client_name = request.form.get("client_name", "").strip()
        sex = request.form.get("sex", "").strip()
        phone = request.form.get("phone", "").strip()
        plate = request.form.get("plate", "").strip().upper()
        color = request.form.get("color", "").strip()
        vehicle_type = request.form.get("vehicle_type", "Standard").strip() or "Standard"
        selected_options = request.form.getlist("options")

        custom_service_name = request.form.get("custom_service_name", "").strip()
        custom_service_amount_raw = request.form.get("custom_service_amount", "").strip()
        custom_amount = 0.0
        if custom_service_amount_raw:
            try:
                custom_amount = float(custom_service_amount_raw)
            except ValueError:
                flash("Le montant de l'autre service est invalide.", "error")
                return redirect(url_for("services"))

        if custom_amount < 0:
            flash("Le montant de l'autre service ne peut pas être négatif.", "error")
            return redirect(url_for("services"))

        has_custom = bool(custom_service_name and custom_amount > 0)
        if (custom_service_name and custom_amount <= 0) or (custom_amount > 0 and not custom_service_name):
            flash("Veuillez renseigner à la fois le nom et le montant de l'autre service.", "error")
            return redirect(url_for("services"))

        if not selected_options and not has_custom:
            flash("Veuillez cocher au moins une prestation ou saisir un autre service avec son montant.", "error")
            return redirect(url_for("services"))

        subtotal = 0.0
        for opt in selected_options:
            lookup_vtype = vehicle_type if (service_category == "CAR WASH" and sub_category == "Lavage Auto") else "Standard"
            p_row = ServicePrice.query.filter_by(
                service_category=service_category,
                sub_category=sub_category,
                option_name=opt,
                vehicle_type=lookup_vtype,
            ).first()
            if p_row:
                subtotal += p_row.price

        options_for_receipt = list(selected_options)
        if has_custom:
            subtotal += custom_amount
            options_for_receipt.append(f"{custom_service_name} ({custom_amount:g} {currency})")

        visit_count = 1
        applied_discount_pct = 0.0
        if service_category in LOYALTY_SERVICES:
            query = ServiceTransaction.query.filter_by(service_category=service_category)
            if plate:
                prev = query.filter(db.func.upper(ServiceTransaction.plate) == plate).count()
                visit_count = prev + 1
            elif phone:
                prev = query.filter(ServiceTransaction.phone == phone).count()
                visit_count = prev + 1
            else:
                prev = query.filter(db.func.lower(ServiceTransaction.client_or_driver_name) == client_name.lower()).count()
                visit_count = prev + 1

            if visit_count % 7 == 0:
                applied_discount_pct = discount_pct

        discount_amount = round((subtotal * applied_discount_pct) / 100.0, 2)
        total_amount = round(subtotal - discount_amount, 2)

        receipt_num = f"NRS-{datetime.now().strftime('%Y%m%d-%H%M%S')}"
        tx = ServiceTransaction(
            receipt_number=receipt_num,
            service_category=service_category,
            sub_category=sub_category,
            client_or_driver_name=client_name,
            sex=sex,
            phone=phone,
            plate=plate,
            vehicle_color=color,
            vehicle_type_or_model=vehicle_type,
            selected_options=", ".join(options_for_receipt),
            visit_count=visit_count,
            subtotal=subtotal,
            discount_percent=applied_discount_pct,
            discount_amount=discount_amount,
            total_amount=total_amount,
            staff_name=session.get("full_name"),
        )
        db.session.add(tx)
        db.session.commit()

        log_activity(
            "SERVICE",
            f"Prestation {service_category} ({sub_category}) — {total_amount} {currency}",
            f"Client/Chauffeur: {client_name} | Options: {', '.join(options_for_receipt)} | Visite #{visit_count}",
        )
        return redirect(url_for("receipt_detail", receipt_id=tx.id))

    return render_template(
        "services.html",
        currency=currency,
        discount_pct=discount_pct,
        price_map=json.dumps(price_map),
        prices=prices,
    )


@app.route("/receipt/<int:receipt_id>")
@login_required
def receipt_detail(receipt_id):
    order = ServiceTransaction.query.get_or_404(receipt_id)
    currency = get_currency()
    return render_template(
        "receipt.html",
        receipt=order,
        currency=currency,
    )


@app.route("/users", methods=["GET", "POST"])
@login_required
def users():
    current_user = User.query.get(session["user_id"])
    currency = get_currency()

    if request.method == "POST":
        action_type = request.form.get("action_type")

        if action_type == "update_profile":
            new_name = request.form.get("full_name", "").strip()
            new_username = request.form.get("username", "").strip()
            new_password = request.form.get("new_password", "").strip()

            existing = User.query.filter(User.username == new_username, User.id != current_user.id).first()
            if existing:
                flash("Cet identifiant est déjà utilisé.", "error")
            else:
                current_user.full_name = new_name
                current_user.username = new_username
                if new_password:
                    current_user.password_hash = generate_password_hash(new_password)
                db.session.commit()
                session["full_name"] = current_user.full_name
                session["username"] = current_user.username
                log_activity("ADMIN", "Modification profil personnel", f"Nouveau nom: {new_name}")
                flash("Vos informations personnelles ont été mises à jour.", "success")

        elif action_type == "cash_out":
            amount = float(request.form.get("amount", 0))
            reason = request.form.get("reason", "").strip()
            if amount <= 0 or not reason:
                flash("Veuillez indiquer un montant valide et un motif précis.", "error")
            else:
                exp = CashExpense(amount=amount, reason=reason, staff_name=current_user.full_name)
                db.session.add(exp)
                db.session.commit()
                log_activity("CAISSE", f"Décaissement de {amount} {currency}", f"Motif: {reason}")
                flash("Décaissement enregistré dans la caisse.", "success")

        elif action_type == "add_staff" and current_user.role == "admin":
            st_name = request.form.get("staff_full_name", "").strip()
            st_user = request.form.get("staff_username", "").strip()
            st_pass = request.form.get("staff_password", "").strip()
            st_role = request.form.get("staff_role", "staff")
            if User.query.filter_by(username=st_user).first():
                flash("Cet identifiant existe déjà.", "error")
            else:
                u = User(
                    full_name=st_name,
                    username=st_user,
                    password_hash=generate_password_hash(st_pass),
                    role=st_role,
                )
                db.session.add(u)
                db.session.commit()
                log_activity("ADMIN", f"Ajout personnel : {st_name} ({st_role})")
                flash("Nouvel utilisateur ajouté avec succès.", "success")

        elif action_type == "delete_staff" and current_user.role == "admin":
            target_id = int(request.form.get("target_id", 0))
            if target_id == current_user.id:
                flash("Vous ne pouvez pas supprimer votre propre compte connecté.", "error")
            else:
                target = User.query.get(target_id)
                if target:
                    log_activity("ADMIN", f"Suppression utilisateur : {target.full_name}")
                    db.session.delete(target)
                    db.session.commit()
                    flash("Utilisateur supprimé.", "success")

        elif action_type == "update_prices" and current_user.role == "admin":
            for p in ServicePrice.query.all():
                field_val = request.form.get(f"price_{p.id}")
                if field_val is not None and field_val != "":
                    p.price = float(field_val)
            new_disc = request.form.get("loyalty_discount_percent")
            if new_disc is not None:
                s = AppSetting.query.filter_by(key="loyalty_discount_percent").first()
                s.value = str(float(new_disc))
            new_curr = request.form.get("currency")
            if new_curr:
                c = AppSetting.query.filter_by(key="currency").first()
                c.value = new_curr.strip()
            db.session.commit()
            log_activity("ADMIN", "Mise à jour de la grille tarifaire et paramètres")
            flash("Tarifs mis à jour avec succès.", "success")

        return redirect(url_for("users"))

    all_users = User.query.order_by(User.id.asc()).all()
    all_prices = ServicePrice.query.order_by(ServicePrice.service_category, ServicePrice.sub_category, ServicePrice.vehicle_type).all()
    expenses = CashExpense.query.order_by(CashExpense.created_at.desc()).limit(20).all()

    return render_template(
        "users.html",
        current_user=current_user,
        all_users=all_users,
        all_prices=all_prices,
        expenses=expenses,
        currency=currency,
        discount_pct=get_loyalty_discount(),
    )


@app.route("/depot", methods=["GET", "POST"])
@login_required
def depot():
    if request.method == "POST":
        action = request.form.get("action")

        if action == "new_product":
            name = request.form.get("name", "").strip()
            unit = request.form.get("unit", "Unité").strip()
            qty = float(request.form.get("quantity", 0))
            threshold = float(request.form.get("min_threshold", 5))
            if DepotProduct.query.filter_by(name=name).first():
                flash("Ce produit existe déjà dans le dépôt.", "error")
            else:
                prod = DepotProduct(name=name, unit=unit, quantity=qty, min_threshold=threshold)
                db.session.add(prod)
                if qty > 0:
                    db.session.add(DepotMovement(
                        product_name=name, movement_type="ENTREE", quantity=qty,
                        note="Stock initial", staff_name=session.get("full_name")
                    ))
                db.session.commit()
                log_activity("DEPOT", f"Nouveau produit créé : {name} ({qty} {unit})")
                flash("Produit enregistré dans le dépôt.", "success")

        elif action == "movement":
            prod_id = int(request.form.get("product_id"))
            m_type = request.form.get("movement_type")  # ENTREE ou SORTIE
            qty = float(request.form.get("quantity", 0))
            note = request.form.get("note", "").strip()
            prod = DepotProduct.query.get_or_404(prod_id)

            if qty <= 0:
                flash("Quantité invalide.", "error")
            elif m_type == "SORTIE" and prod.quantity < qty:
                flash(f"Stock insuffisant pour {prod.name} (Disponible : {prod.quantity} {prod.unit}).", "error")
            else:
                if m_type == "ENTREE":
                    prod.quantity += qty
                else:
                    prod.quantity -= qty
                prod.updated_at = datetime.now()

                mv = DepotMovement(
                    product_name=prod.name, movement_type=m_type,
                    quantity=qty, note=note, staff_name=session.get("full_name")
                )
                db.session.add(mv)
                db.session.commit()
                log_activity("DEPOT", f"{m_type} stock : {prod.name} ({qty} {prod.unit})", note)
                flash(f"Mouvement ({m_type}) enregistré.", "success")

        return redirect(url_for("depot"))

    products = DepotProduct.query.order_by(DepotProduct.name.asc()).all()
    alerts = [p for p in products if p.quantity <= p.min_threshold]
    movements = DepotMovement.query.order_by(DepotMovement.created_at.desc()).limit(30).all()

    return render_template("depot.html", products=products, alerts=alerts, movements=movements)


@app.route("/historique")
@login_required
def historique():
    filter_date = request.args.get("date", "").strip()
    filter_cat = request.args.get("category", "").strip()
    search_q = request.args.get("q", "").strip()

    tx_query = ServiceTransaction.query
    exp_query = CashExpense.query
    dep_query = DepotMovement.query
    log_query = ActivityLog.query

    if filter_date:
        start_dt = datetime.strptime(filter_date, "%Y-%m-%d")
        end_dt = datetime.combine(start_dt.date(), datetime.max.time())
        tx_query = tx_query.filter(ServiceTransaction.created_at.between(start_dt, end_dt))
        exp_query = exp_query.filter(CashExpense.created_at.between(start_dt, end_dt))
        dep_query = dep_query.filter(DepotMovement.created_at.between(start_dt, end_dt))
        log_query = log_query.filter(ActivityLog.created_at.between(start_dt, end_dt))

    if search_q:
        like_q = f"%{search_q}%"
        tx_query = tx_query.filter(
            db.or_(
                ServiceTransaction.client_or_driver_name.ilike(like_q),
                ServiceTransaction.plate.ilike(like_q),
                ServiceTransaction.staff_name.ilike(like_q),
                ServiceTransaction.service_category.ilike(like_q),
            )
        )
        log_query = log_query.filter(
            db.or_(
                ActivityLog.action.ilike(like_q),
                ActivityLog.details.ilike(like_q),
                ActivityLog.staff_name.ilike(like_q),
            )
        )

    if filter_cat:
        log_query = log_query.filter(ActivityLog.category == filter_cat)

    transactions = tx_query.order_by(ServiceTransaction.created_at.desc()).limit(100).all()
    expenses = exp_query.order_by(CashExpense.created_at.desc()).limit(100).all()
    depot_moves = dep_query.order_by(DepotMovement.created_at.desc()).limit(100).all()
    logs = log_query.order_by(ActivityLog.created_at.desc()).limit(150).all()

    return render_template(
        "historique.html",
        transactions=transactions,
        expenses=expenses,
        depot_moves=depot_moves,
        logs=logs,
        filter_date=filter_date,
        filter_cat=filter_cat,
        search_q=search_q,
        currency=get_currency(),
    )


@app.route("/export_excel")
@login_required
def export_excel():
    target_date_str = request.args.get("date", "").strip()
    wb = openpyxl.Workbook()
    header_fill = PatternFill(start_color="0F172A", end_color="0F172A", fill_type="solid")
    header_font = Font(color="FFFFFF", bold=True)

    def style_header(ws):
        for cell in ws[1]:
            cell.fill = header_fill
            cell.font = header_font

    ws1 = wb.active
    ws1.title = "Prestations_Caisse"
    ws1.append(["Date/Heure", "N° Reçu", "Service", "Sous-catégorie", "Client/Chauffeur", "Sexe", "Plaque/Tél", "Options", "Visite #", "Total", "Agent"])

    tx_q = ServiceTransaction.query
    exp_q = CashExpense.query
    dep_q = DepotMovement.query
    log_q = ActivityLog.query

    if target_date_str:
        start_dt = datetime.strptime(target_date_str, "%Y-%m-%d")
        end_dt = datetime.combine(start_dt.date(), datetime.max.time())
        tx_q = tx_q.filter(ServiceTransaction.created_at.between(start_dt, end_dt))
        exp_q = exp_q.filter(CashExpense.created_at.between(start_dt, end_dt))
        dep_q = dep_q.filter(DepotMovement.created_at.between(start_dt, end_dt))
        log_q = log_q.filter(ActivityLog.created_at.between(start_dt, end_dt))

    for t in tx_q.order_by(ServiceTransaction.created_at.desc()).all():
        ws1.append([
            t.created_at.strftime("%Y-%m-%d %H:%M"), t.receipt_number, t.service_category,
            t.sub_category, t.client_or_driver_name, t.sex, t.plate or t.phone or "-",
            t.selected_options, t.visit_count, t.total_amount, t.staff_name
        ])
    style_header(ws1)

    ws2 = wb.create_sheet("Decaissements")
    ws2.append(["Date/Heure", "Montant", "Motif", "Agent"])
    for e in exp_q.order_by(CashExpense.created_at.desc()).all():
        ws2.append([e.created_at.strftime("%Y-%m-%d %H:%M"), e.amount, e.reason, e.staff_name])
    style_header(ws2)

    ws3 = wb.create_sheet("Mouvements_Depot")
    ws3.append(["Date/Heure", "Produit", "Type", "Quantité", "Note", "Agent"])
    for d in dep_q.order_by(DepotMovement.created_at.desc()).all():
        ws3.append([d.created_at.strftime("%Y-%m-%d %H:%M"), d.product_name, d.movement_type, d.quantity, d.note or "", d.staff_name])
    style_header(ws3)

    ws4 = wb.create_sheet("Journal_Activites")
    ws4.append(["Date/Heure", "Catégorie", "Action", "Détails", "Agent"])
    for l in log_q.order_by(ActivityLog.created_at.desc()).all():
        ws4.append([l.created_at.strftime("%Y-%m-%d %H:%M"), l.category, l.action, l.details or "", l.staff_name])
    style_header(ws4)

    output = io.BytesIO()
    wb.save(output)
    output.seek(0)

    suffix = target_date_str if target_date_str else "complet"
    filename = f"Nourish_Rapport_{suffix}.xlsx"
    log_activity("ADMIN", f"Export Excel généré ({filename})")
    return send_file(output, as_attachment=True, download_name=filename, mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")


with app.app_context():
    try:
        init_db()
    except Exception as e:
        print(f"Erreur lors de init_db(): {e}")


if __name__ == "__main__":
    port = int(os.environ.get("PORT", 5000))
    app.run(host="0.0.0.0", port=port, debug=True)

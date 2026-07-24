import json

from flask import Blueprint, render_template, request, redirect, url_for, session, flash
from werkzeug.security import check_password_hash, generate_password_hash
from models import db, User, ActivityLog

bp = Blueprint('auth', __name__)

@bp.route('/login', methods=['GET','POST'])
def login():
    if request.method == 'POST':
        username = request.form['username']
        password = request.form['password']
        user = User.query.filter_by(username=username, archived_at=None).first()
        if user and check_password_hash(user.password, password):
            session.clear()
            session.permanent = True
            session['user_id'] = user.id
            session['username'] = user.username
            session['role'] = user.role
            session['must_change_password'] = bool(user.must_change_password)
            db.session.add(ActivityLog(
                user=user.username,
                user_role=user.role,
                action="LOGIN",
                table_name="user",
                module="Authentication",
                record_id=str(user.id),
                record_label=user.username,
                previous_values=json.dumps({}),
                new_values=json.dumps({"status": "Login successful"}),
                changed_fields=json.dumps({"status": {"old": None, "new": "Login successful"}}),
                ip_address=request.remote_addr
            ))
            db.session.commit()
            flash('Logged in as %s' % user.username, 'success')
            if user.must_change_password:
                return redirect(url_for('change_password'))
            return redirect(url_for('index'))
        db.session.add(ActivityLog(
            user=username or "unknown",
            user_role=user.role if user else "unknown",
            action="LOGIN FAILED",
            table_name="user",
            module="Authentication",
            record_id=str(user.id) if user else None,
            record_label=username or "unknown",
            previous_values=json.dumps({}),
            new_values=json.dumps({"status": "Invalid credentials"}),
            changed_fields=json.dumps({"status": {"old": None, "new": "Invalid credentials"}}),
            ip_address=request.remote_addr
        ))
        db.session.commit()
        flash('Invalid credentials', 'danger')
    return render_template('login.html')

@bp.route('/logout')
def logout():
    if session.get("user_id"):
        db.session.add(ActivityLog(
            user=session.get("username") or "unknown",
            user_role=session.get("role"),
            action="LOGOUT",
            table_name="user",
            module="Authentication",
            record_id=str(session.get("user_id")),
            record_label=session.get("username"),
            previous_values=json.dumps({"status": "Logged in"}),
            new_values=json.dumps({"status": "Logged out"}),
            changed_fields=json.dumps({"status": {"old": "Logged in", "new": "Logged out"}}),
            ip_address=request.remote_addr
        ))
        db.session.commit()
    session.clear()
    flash('Logged out', 'info')
    return redirect(url_for('auth.login'))

def pwd_hash(pw):
    return generate_password_hash(pw)

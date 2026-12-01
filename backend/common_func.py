from threading import Thread
from django.conf import settings
from django.template.loader import render_to_string
from django.core.mail import  get_connection

from backend.models import UserMenuPermission, Technician


def get_technician_portal_profile(user):
    """Return active Technician profile if user is a dedicated non-admin technician portal account."""
    if not user or not getattr(user, 'is_authenticated', False):
        return None
    if getattr(user, 'is_superuser', False) or getattr(user, 'is_staff', False):
        return None
    tech = Technician.objects.filter(user=user, deleted=False, is_active=True).first()
    if not tech:
        return None
    if UserMenuPermission.objects.filter(user=user, is_active=True, can_view=True).exists():
        return None
    return tech


def checkUserPermission(request, access_type, menu_url):
    try:
        user_permissions = {
            "can_view": "can_view",
            "can_add": "can_add",
            "can_update": "can_update",
            "can_edit": "can_update",
            "can_delete": "can_delete",
        }

        if request.user.is_superuser:
            return True

        check_user_permission = UserMenuPermission.objects.filter(
            user_id=request.user.id, is_active=True, **{user_permissions[access_type]: True}, menu__menu_url=menu_url,
        )

        if check_user_permission:
            return True
        else:
            return False
    except Exception:
        return False

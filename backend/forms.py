import re
from django import forms
from django.contrib.auth.models import User
from backend.models import (
    WebImages,
    Maintenance,
    Equipment,
    Building,
)

PHONE_REGEX = re.compile(r'^[0-9+\-\s()]{7,20}$')


def validate_phone_value(value):
    val = (value or '').strip()
    if not val:
        return ''
    digits_only = re.sub(r'\D', '', val)
    if not PHONE_REGEX.match(val) or len(digits_only) < 7 or len(digits_only) > 15:
        raise forms.ValidationError(
            "Enter a valid phone number (7–15 digits; only numbers, +, -, spaces, and parentheses allowed)."
        )
    return val

TAILWIND_TEXT = (
    "h-11 w-full mt-1 rounded-lg bg-[var(--bg-color)] px-3 text-sm "
    "ring-1 ring-[var(--border-color)] outline-none "
    "focus:ring-[var(--primary-color)]/40"
)

TAILWIND_TEXTAREA = (
    "h-11 w-full mt-1 pt-2 rounded-lg bg-[var(--bg-color)] px-3 text-sm "
    "ring-1 ring-[var(--border-color)] outline-none "
    "focus:ring-[var(--primary-color)]/40"
)

TAILWIND_SELECT = (
    "h-11 w-full mt-1 appearance-none rounded-lg bg-[var(--bg-color)] px-3 pr-10 text-sm "
    "ring-1 ring-[var(--border-color)] outline-none "
    "focus:ring-[var(--primary-color)]/40"
)

GENDER_CHOICES = (
    ("male", "Male"),
    ("female", "Female"),
    ("other", "Other"),
)




class CustomUserLoginForm(forms.Form):
    """
    Custom form for user login (supports username or email).
    """
    username = forms.CharField(
        max_length=150, required=True,
        widget=forms.TextInput(attrs={'placeholder': 'Enter your email or username', 'class': 'h-14 w-full rounded-md border border-slate-200 bg-[#A5B4FC26] pl-9 pr-3 text-sm outline-none transition focus:border-brand-600 focus:bg-white'})
    )
    password = forms.CharField(
        max_length=128, required=True,
        widget=forms.PasswordInput(attrs={'placeholder': 'Enter your password', 'class': 'h-14 w-full rounded-md border border-slate-200 bg-[#A5B4FC26] pl-9 pr-10 text-sm outline-none transition focus:border-brand-600 focus:bg-white'})
    )

    def clean_username(self):
        username = self.cleaned_data.get('username')
        return username.strip() if username else username

    def clean_password(self):
        password = self.cleaned_data.get('password')
        return password


FORM_INPUT_CLS = (
    "w-full bg-white border border-[#EAEAE9] rounded-[10px] px-3.5 py-2.5 text-[13.5px] "
    "text-[#2B2823] placeholder-[#BDBCBB] outline-none transition focus:border-[#0B7A44]"
)


class UserCreateForm(forms.ModelForm):
    first_name = forms.CharField(
        label="First Name",
        max_length=100,
        required=True,
        widget=forms.TextInput(attrs={
            "placeholder": "Enter first name",
            "class": FORM_INPUT_CLS,
            "id": "first_name",
        }),
    )
    last_name = forms.CharField(
        label="Last Name",
        max_length=100,
        required=False,
        widget=forms.TextInput(attrs={
            "placeholder": "Enter last name",
            "class": FORM_INPUT_CLS,
            "id": "last_name",
        }),
    )
    email = forms.EmailField(
        label="Email Address",
        required=True,
        widget=forms.EmailInput(attrs={
            "placeholder": "user@example.com",
            "class": FORM_INPUT_CLS,
            "id": "email",
        }),
    )
    username = forms.CharField(
        label="Username",
        max_length=150,
        required=False,
        widget=forms.TextInput(attrs={
            "placeholder": "Optional — defaults to email address",
            "class": FORM_INPUT_CLS,
            "id": "username",
        }),
    )
    phone = forms.CharField(
        label="Phone Number",
        max_length=20,
        required=False,
        widget=forms.TextInput(attrs={
            "type": "tel",
            "inputmode": "tel",
            "pattern": r"[0-9+\-\s()]{7,20}",
            "title": "Enter a valid phone number (7–15 digits)",
            "placeholder": "e.g. +880 17XX-XXXXXX",
            "class": FORM_INPUT_CLS,
            "id": "phone",
        }),
    )
    password = forms.CharField(
        label="Password",
        min_length=8,
        max_length=128,
        required=True,
        widget=forms.PasswordInput(attrs={
            "placeholder": "Minimum 8 characters",
            "class": FORM_INPUT_CLS,
            "id": "password",
            "autocomplete": "new-password",
        }),
    )
    is_active = forms.BooleanField(
        label="Active Account",
        required=False,
        initial=True,
    )

    class Meta:
        model = User
        fields = ["first_name", "last_name", "email"]

    def clean_first_name(self):
        val = (self.cleaned_data.get("first_name") or "").strip()
        if not val:
            raise forms.ValidationError("First name is required.")
        return val

    def clean_email(self):
        email = (self.cleaned_data.get("email") or "").strip().lower()
        if not email:
            raise forms.ValidationError("Email address is required.")
        if User.objects.filter(email__iexact=email).exists():
            raise forms.ValidationError("A user with this email address already exists.")
        return email

    def clean_phone(self):
        return validate_phone_value(self.cleaned_data.get("phone"))

    def clean(self):
        cleaned = super().clean()
        email = cleaned.get("email") or ""
        raw_username = (cleaned.get("username") or "").strip()
        final_username = raw_username or email
        if final_username and User.objects.filter(username__iexact=final_username).exists():
            if raw_username:
                self.add_error("username", "This username is already taken.")
            else:
                self.add_error("email", "A user account with this username/email already exists.")
        cleaned["username"] = final_username
        return cleaned

    def save(self, commit=True):
        user = super().save(commit=False)
        user.first_name = self.cleaned_data["first_name"]
        user.last_name = (self.cleaned_data.get("last_name") or "").strip()
        user.email = self.cleaned_data["email"]
        user.username = self.cleaned_data["username"]
        user.is_active = bool(self.cleaned_data.get("is_active", True))
        user.set_password(self.cleaned_data["password"])
        if commit:
            user.save()
        return user


class UserUpdateForm(forms.ModelForm):
    first_name = forms.CharField(
        label="First Name",
        max_length=100,
        required=True,
        widget=forms.TextInput(attrs={
            "placeholder": "Enter first name",
            "class": FORM_INPUT_CLS,
            "id": "first_name",
        }),
    )
    last_name = forms.CharField(
        label="Last Name",
        max_length=100,
        required=False,
        widget=forms.TextInput(attrs={
            "placeholder": "Enter last name",
            "class": FORM_INPUT_CLS,
            "id": "last_name",
        }),
    )
    email = forms.EmailField(
        label="Email Address",
        required=True,
        widget=forms.EmailInput(attrs={
            "placeholder": "user@example.com",
            "class": FORM_INPUT_CLS,
            "id": "email",
        }),
    )
    username = forms.CharField(
        label="Username",
        max_length=150,
        required=True,
        widget=forms.TextInput(attrs={
            "placeholder": "Enter username",
            "class": FORM_INPUT_CLS,
            "id": "username",
        }),
    )
    is_active = forms.BooleanField(
        label="Active Account",
        required=False,
    )

    class Meta:
        model = User
        fields = ["first_name", "last_name", "email", "username", "is_active"]

    def clean_first_name(self):
        val = (self.cleaned_data.get("first_name") or "").strip()
        if not val:
            raise forms.ValidationError("First name is required.")
        return val

    def clean_email(self):
        email = (self.cleaned_data.get("email") or "").strip().lower()
        if User.objects.exclude(pk=self.instance.pk).filter(email__iexact=email).exists():
            raise forms.ValidationError("Another user with this email address already exists.")
        return email

    def clean_username(self):
        username = (self.cleaned_data.get("username") or "").strip()
        if not username:
            raise forms.ValidationError("Username is required.")
        if User.objects.exclude(pk=self.instance.pk).filter(username__iexact=username).exists():
            raise forms.ValidationError("This username is already taken.")
        return username


class MaintenanceForm(forms.ModelForm):
    """Form for creating and editing Maintenance sessions"""
    
    building = forms.ModelChoiceField(
        queryset=Building.objects.filter(deleted=False, is_active=True).order_by('-created_at'),
        required=True,
        widget=forms.Select(attrs={
            'class': f'{TAILWIND_SELECT} select2-items',
            'id': 'building_select',
        }),
        label="Building"
    )
    
    equipment = forms.ModelMultipleChoiceField(
        queryset=Equipment.objects.none(),
        required=False,
        widget=forms.CheckboxSelectMultiple(attrs={
            'class': 'equipment-checkbox',
            'id': 'equipment_select',
        }),
        label="Equipment"
    )
    
    maintenance_serial = forms.CharField(
        max_length=100,
        required=False,
        widget=forms.TextInput(attrs={
            'placeholder': 'Leave empty to auto-generate (e.g. MT-XXXXXX)',
            'class': TAILWIND_TEXT,
        }),
        label="Maintenance Serial"
    )
    
    qr_code = forms.CharField(
        max_length=100,
        required=False,
        widget=forms.TextInput(attrs={
            'placeholder': 'Leave empty to auto-generate QR code',
            'class': TAILWIND_TEXT,
        }),
        label="QR Code Value"
    )
    
    class Meta:
        model = Maintenance
        fields = ['building', 'equipment', 'maintenance_serial', 'qr_code']
    
    def __init__(self, *args, **kwargs):
        super().__init__(*args, **kwargs)
        # If editing, load equipment for the selected building
        if self.instance and self.instance.building_id:
            self.fields['equipment'].queryset = Equipment.objects.filter(
                building=self.instance.building,
                deleted=False,
                is_active=True
            )

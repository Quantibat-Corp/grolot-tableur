"""AO privé du banc de parité, créé dans la base locale de l'API (jamais en staging ni en production).

Lancé par le banc avec `manage.py shell` depuis GROLOT_API_DIR. Le lot sert d'appui à une étude recréée à chaque
run ; l'AO porte un idweb `TEST-` et un objet qui le marquent comme donnée de test. L'entreprise est celle du
compte e2e, lue par son adresse (GROLOT_E2E_EMAIL), sans mot de passe.
"""
import os

from django.conf import settings
from mainapp.models import Tender, TenderLot
from django.contrib.auth import get_user_model

if not settings.DEBUG and os.environ.get("DJANGO_ENV") != "local":
    raise SystemExit("Banc de parité : base locale seulement.")

user = get_user_model().objects.get(email=os.environ["GROLOT_E2E_EMAIL"])
company = getattr(user, "company", None) or user.companies.first()
tender, _ = Tender.objects.get_or_create(
    idweb="TEST-PARITE-TABLEUR",
    defaults={
        "subject": "Banc de parité du tableur (données de test)",
        "source": "USER_UPLOAD",
        "created_by_company": company,
    },
)
lot, _ = TenderLot.objects.get_or_create(tender=tender, lot_number="1", defaults={"title": "Banc de parité"})
print(f"LOT={lot.id}")

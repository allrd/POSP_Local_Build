from django.contrib import admin
from django.contrib.auth import views as auth_views
from django.urls import path

from core import views

urlpatterns = [
    path("admin/", admin.site.urls),
    path(
        "login/",
        auth_views.LoginView.as_view(template_name="registration/login.html"),
        name="login",
    ),
    path("logout/", auth_views.LogoutView.as_view(), name="logout"),
    path("", views.dashboard, name="dashboard"),
    path("imports/new/", views.new_import, name="new_import"),
    path("imports/<int:batch_id>/", views.import_detail, name="import_detail"),
    # Two separate policy pages; no combined policy listing.
    path("policies/", views.policy_list, name="policy_list"),
    path(
        "policies/nonpositive/",
        views.nonpositive_policy_list,
        name="nonpositive_policy_list",
    ),
    # Separate Excel downloads for the two physical PostgreSQL tables.
    path(
        "export/positive/",
        views.export_positive_policies,
        name="export_positive_policies",
    ),
    path(
        "export/nonpositive/",
        views.export_nonpositive_policies,
        name="export_nonpositive_policies",
    ),
    # Preserve the previous route name for any existing template/form reference.
    path("export/", views.export_master, name="export_master"),
]

from django.contrib import admin
from django.urls import path
from django.contrib.auth import views as auth_views
from core import views
urlpatterns = [
 path('admin/', admin.site.urls),
 path('login/', auth_views.LoginView.as_view(template_name='registration/login.html'), name='login'),
 path('logout/', auth_views.LogoutView.as_view(), name='logout'),
 path('', views.dashboard, name='dashboard'),
 path('imports/new/', views.new_import, name='new_import'),
 path('imports/<int:batch_id>/', views.import_detail, name='import_detail'),
 path('policies/', views.policy_list, name='policy_list'),
 path('export/', views.export_master, name='export_master'),
]

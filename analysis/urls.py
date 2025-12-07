from django.urls import path
from . import views

urlpatterns = [
    path('', views.home, name='home'),    
    path('rankings/', views.rankings_view, name='rankings'),
    path('analysis/transactions/', views.all_transactions_view, name='all_transactions'),    
    path('best-decisions/', views.best_decisions_view, name='best_decisions'),
    path('worst-decisions/', views.worst_decisions_view, name='worst_decisions'),    
    path('analysis/turnover/', views.turnover_view, name='turnover'),
    path('analysis/hhi/', views.hhi_view, name='hhi'),
    path('analysis/leader/', views.leader_view, name='leader'),
    path('analysis/shaky-hands/', views.shaky_view, name='shaky_hands'),
    path('analysis/similarity/', views.similarity_view, name='similarity'),
    path('analysis/fund-detail/', views.fund_detail_view, name='fund_detail'),
    path('top-bottom/', views.top_bottom_view, name='top_bottom'),
    path('export/<str:data_type>/', views.export_data, name='export_data'),
]


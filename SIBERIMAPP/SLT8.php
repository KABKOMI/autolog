<!DOCTYPE html>
<html lang="fr">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title>SIBERIM AUTO | Gestion Logistique & Rentabilité Multi-postes 2026</title>
    <script src="https://cdn.jsdelivr.net/npm/@tailwindcss/browser@4"></script>
    <link rel="stylesheet" href="https://cdnjs.cloudflare.com/ajax/libs/font-awesome/6.4.0/css/all.min.css">
    <script src="https://cdn.jsdelivr.net/npm/chart.js"></script>
    <script src="https://cdn.jsdelivr.net/npm/xlsx@0.18.5/dist/xlsx.full.min.js"></script>
    <style>
        .custom-scrollbar::-webkit-scrollbar { width: 6px; height: 6px; }
        .custom-scrollbar::-webkit-scrollbar-track { background: #f1f5f9; }
        .custom-scrollbar::-webkit-scrollbar-thumb { background: #cbd5e1; border-radius: 4px; }
        
        .bg-watermark { position: relative; }
        .bg-watermark::before {
            content: ""; position: absolute; inset: 0;
            background-image: var(--watermark-url, url('IMG-20260508-WA0186.jpg'));
            background-repeat: no-repeat; background-position: center center;
            background-size: 450px; opacity: 0.03; pointer-events: none; z-index: 0;
        }

        @media print {
            body { background: white !important; color: black !important; overflow: visible !important; height: auto !important; }
            header, aside, #login-screen, .fixed, button, select, #search-container, th:last-child, td:last-child, .date-filter-container, .no-print { display: none !important; }
            main { padding: 0 !important; margin: 0 !important; width: 100% !important; display: block !important; overflow: visible !important; }
            .bg-watermark::before { display: none !important; }
            .grid { display: grid !important; grid-template-columns: repeat(2, minmax(0, 1fr)) !important; gap: 15px !important; }
            tr { page-break-inside: avoid !important; }
            table { page-break-inside: auto !important; }
            .overflow-y-auto { max-height: none !important; overflow: visible !important; }
        }
    </style>
</head>
<body class="bg-slate-50 font-sans text-slate-800 antialiased h-screen flex flex-col overflow-hidden">

    <div id="login-screen" class="fixed inset-0 bg-slate-900 flex items-center justify-center p-4 z-50">
        <div class="absolute inset-0 opacity-10 bg-cover bg-center login-bg-watermark" style="background-image: url('IMG-20260508-WA0186.jpg');"></div>
        <div class="bg-white/95 backdrop-blur-md rounded-2xl p-8 border border-slate-200 shadow-2xl max-w-sm w-full space-y-6 relative z-10">
            <div class="text-center space-y-2">
                <div class="w-20 h-20 bg-slate-100 rounded-2xl mx-auto flex items-center justify-center border border-slate-200 overflow-hidden shadow-md">
                    <img id="login-app-logo" src="IMG-20260508-WA0186.jpg" alt="Logo" class="w-full h-full object-cover" onerror="this.parentElement.innerHTML='<i class=\'fa-solid fa-truck-moving text-indigo-600 text-3xl\'></i>'">
                </div>
                <h2 id="login-app-title" class="text-xl font-black text-slate-900 tracking-tight">SIBERIM AUTO</h2>
                <p class="text-xs text-slate-500 font-medium">Gestion Multi-postes &bull; Session 2026</p>
            </div>
            <div id="login-error" class="hidden text-center text-xs font-semibold bg-rose-50 text-rose-600 border border-rose-100 py-2 rounded-xl">
                <i class="fa-solid fa-triangle-exclamation mr-1"></i> Identifiants incorrects ou droits insuffisants.
            </div>
            <form onsubmit="handleLogin(event)" class="space-y-4">
                <div class="space-y-1">
                    <label class="text-[10px] font-bold text-slate-400 uppercase tracking-wider">Identifiant</label>
                    <div class="relative">
                        <span class="absolute inset-y-0 left-0 pl-3 flex items-center text-slate-400"><i class="fa-solid fa-user text-xs"></i></span>
                        <input type="text" id="login-username" required class="w-full pl-9 pr-4 py-2.5 bg-slate-50 border border-slate-200 rounded-xl text-xs focus:outline-none focus:border-indigo-500 focus:bg-white transition">
                    </div>
                </div>
                <div class="space-y-1">
                    <label class="text-[10px] font-bold text-slate-400 uppercase tracking-wider">Mot de passe</label>
                    <div class="relative">
                        <span class="absolute inset-y-0 left-0 pl-3 flex items-center text-slate-400"><i class="fa-solid fa-lock text-xs"></i></span>
                        <input type="password" id="login-password" required class="w-full pl-9 pr-4 py-2.5 bg-slate-50 border border-slate-200 rounded-xl text-xs focus:outline-none focus:border-indigo-500 focus:bg-white transition">
                    </div>
                </div>
                <button type="submit" class="w-full bg-indigo-600 hover:bg-indigo-700 text-white font-bold text-xs py-3 rounded-xl shadow-lg shadow-indigo-600/20 transition">
                    <i class="fa-solid fa-right-to-bracket mr-1"></i> Se connecter au réseau
                </button>
            </form>
            <div id="login-footer-title" class="text-[10px] text-center text-slate-400">SIBERIM AUTO Logistique &copy; 2026</div>
        </div>
    </div>

    <header class="bg-white border-b border-slate-200 px-6 py-4 flex items-center justify-between shadow-xs shrink-0 z-10">
        <div class="flex items-center space-x-4">
            <div id="logo-zone" class="bg-slate-100 rounded-xl flex items-center justify-center border border-slate-200 w-12 h-12 overflow-hidden shadow-xs">
                <img id="app-logo" src="IMG-20260508-WA0186.jpg" alt="Logo" class="w-full h-full object-cover">
            </div>
            <div>
                <h1 id="main-app-title" class="text-lg font-bold text-slate-900 tracking-tight">SIBERIM AUTO</h1>
                <p id="main-app-subtitle" class="text-xs text-indigo-600 font-semibold uppercase tracking-wider">Pilotage Logistique Multiposte & Suivi Analytique &bull; 2026</p>
            </div>
        </div>
        <div class="flex items-center space-x-3">
            <div id="sync-indicator" class="bg-emerald-50 text-emerald-700 border border-emerald-200 rounded-xl px-2.5 py-1.5 flex items-center text-[11px] font-semibold">
                <span class="w-2 h-2 rounded-full bg-emerald-500 animate-pulse mr-2"></span> Synchronisé
            </div>
            <div id="user-badge" class="bg-slate-100 border border-slate-200 rounded-xl px-3 py-1.5 flex items-center space-x-2 text-xs">
                <span class="text-slate-500 font-medium">Agent :</span>
                <span id="current-user-name" class="font-bold text-slate-800 capitalize">...</span>
            </div>
            <button onclick="handleLogout()" class="text-xs bg-slate-900 text-slate-200 font-semibold px-3 py-2 rounded-xl hover:bg-slate-800 transition">
                <i class="fa-solid fa-power-off"></i>
            </button>
        </div>
    </header>

    <div class="flex flex-1 overflow-hidden">
        <aside class="w-64 bg-slate-900 text-slate-300 flex flex-col border-r border-slate-800 shrink-0 z-10">
            <div class="p-4 border-b border-slate-800">
                <p class="text-xs font-bold text-slate-400 uppercase tracking-wider">Navigation Principale</p>
            </div>
            <nav id="sidebar-menu" class="flex-1 overflow-y-auto p-2 space-y-1 custom-scrollbar">
                <button onclick="selectView('dashboard')" id="btn-view-dashboard" class="view-btn w-full text-left flex items-center space-x-3 px-3 py-2.5 rounded-lg font-medium transition">
                    <i class="fa-solid fa-chart-pie text-cyan-400 text-xs"></i> <span>Tableau de Bord</span>
                </button>
                <button onclick="selectView('preview')" id="btn-view-preview" class="view-btn w-full text-left flex items-center space-x-3 px-3 py-2.5 rounded-lg font-medium transition">
                    <i class="fa-solid fa-truck text-emerald-400 text-xs"></i> <span>Suivi Analytique Camion</span>
                </button>
                <button onclick="selectView('chauffeur_preview')" id="btn-view-chauffeur_preview" class="view-btn w-full text-left flex items-center space-x-3 px-3 py-2.5 rounded-lg font-medium transition">
                    <i class="fa-solid fa-id-card text-amber-400 text-xs"></i> <span>Fiche & Salaire Chauffeur</span>
                </button>
                <button onclick="selectView('Historique_Mouvements')" id="btn-view-Historique_Mouvements" class="view-btn w-full text-left flex items-center space-x-3 px-3 py-2.5 rounded-lg font-medium transition">
                    <i class="fa-solid fa-history text-slate-400 text-xs"></i> <span>Historique des Flux</span>
                </button>
                <button onclick="selectView('configuration_systeme')" id="btn-view-configuration_systeme" class="view-btn w-full text-left flex items-center space-x-3 px-3 py-2.5 rounded-lg font-medium transition">
                    <i class="fa-solid fa-sliders text-violet-400 text-xs"></i> <span>Personnalisation & Base</span>
                </button>
                
                <div class="pt-4 pb-2 px-3">
                    <p class="text-[10px] font-bold text-slate-500 uppercase tracking-wider">Registres de Données (BD)</p>
                </div>
                <div id="excel-sheets-container" class="space-y-1"></div>
            </nav>
        </aside>

        <main class="flex-1 flex flex-col bg-slate-50 overflow-hidden p-6 space-y-5 bg-watermark">
            <div class="flex flex-col xl:flex-row xl:items-center xl:justify-between shrink-0 gap-4 z-10 bg-white/60 p-3 rounded-xl border border-slate-200/60">
                <div>
                    <h2 id="page-title" class="text-lg font-bold text-slate-900">Chargement...</h2>
                    <p id="page-desc" class="text-xs text-slate-500">Veuillez patienter.</p>
                </div>
                
                <div class="date-filter-container flex flex-wrap items-center gap-3 bg-white border border-slate-200 px-3 py-1.5 rounded-xl shadow-xs">
                    <div class="flex items-center space-x-1 text-slate-400 text-xs font-semibold uppercase">
                        <i class="fa-solid fa-calendar-days text-indigo-500"></i><span>Période :</span>
                    </div>
                    <div class="flex items-center space-x-2 text-xs">
                        <label class="text-slate-400 text-[10px] uppercase font-bold">Du</label>
                        <input type="date" id="filter-start-date" onchange="triggerGlobalRefresh()" class="border border-slate-200 rounded-lg px-2 py-1 focus:outline-none focus:border-indigo-500 font-medium">
                    </div>
                    <div class="flex items-center space-x-2 text-xs">
                        <label class="text-slate-400 text-[10px] uppercase font-bold">Au</label>
                        <input type="date" id="filter-end-date" onchange="triggerGlobalRefresh()" class="border border-slate-200 rounded-lg px-2 py-1 focus:outline-none focus:border-indigo-500 font-medium">
                    </div>
                    <button onclick="clearDateFilters()" class="text-[11px] text-slate-400 hover:text-red-500 font-medium ml-1 transition"><i class="fa-solid fa-circle-xmark"></i> Effacer</button>
                </div>

                <div class="flex items-center space-x-2 shrink-0 self-end xl:self-auto">
                    <button id="btn-export-excel" onclick="exporterVersExcel()" class="hidden bg-emerald-600 hover:bg-emerald-700 text-white font-semibold text-xs px-4 py-2.5 rounded-xl shadow-md transition flex items-center space-x-2 cursor-pointer">
                        <i class="fa-solid fa-file-excel"></i> <span>Exporter en Excel</span>
                    </button>
                    <button onclick="window.print()" class="bg-slate-900 hover:bg-slate-800 text-white font-semibold text-xs px-4 py-2.5 rounded-xl shadow-md transition flex items-center space-x-2 cursor-pointer">
                        <i class="fa-solid fa-print"></i> <span>Imprimer</span>
                    </button>
                    <div id="search-container" class="hidden relative w-44 sm:w-56">
                        <span class="absolute inset-y-0 left-0 flex items-center pl-3 text-slate-400"><i class="fa-solid fa-magnifying-glass text-xs"></i></span>
                        <input type="text" id="db-search" placeholder="Filtrer ce registre..." class="w-full pl-9 pr-4 py-2 bg-white/90 border border-slate-200 rounded-xl text-xs focus:outline-none focus:border-indigo-500 shadow-xs transition">
                    </div>
                    <button id="btn-add-row" onclick="ouvrirFormulaireAjout()" class="hidden bg-indigo-600 hover:bg-indigo-700 text-white font-semibold text-xs px-4 py-2.5 rounded-xl shadow-md transition items-center space-x-2">
                        <i class="fa-solid fa-plus text-xs"></i> <span>Ajouter</span>
                    </button>
                </div>
            </div>

            <div id="vidange-alert-zone" class="hidden shrink-0 z-10"></div>
            
            <div id="kpi-grid" class="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-4 gap-4 shrink-0 z-10"></div>

            <div class="flex-1 overflow-hidden flex flex-col z-10">
                <div id="view-dashboard-section" class="hidden flex-1 overflow-y-auto space-y-6 pr-1 custom-scrollbar">
                    <div class="grid grid-cols-1 lg:grid-cols-3 gap-6">
                        <div class="bg-white/90 backdrop-blur-xs p-5 border border-slate-200 rounded-xl shadow-xs lg:col-span-2">
                            <h3 class="text-xs font-bold text-slate-500 uppercase tracking-wider mb-4"><i class="fa-solid fa-chart-column text-indigo-500 mr-2"></i>Performance Économique sur la Période</h3>
                            <div class="h-64"><canvas id="chart-performance"></canvas></div>
                        </div>
                        <div class="bg-white/90 backdrop-blur-xs p-5 border border-slate-200 rounded-xl shadow-xs">
                            <h3 class="text-xs font-bold text-slate-500 uppercase tracking-wider mb-4"><i class="fa-solid fa-chart-pie text-rose-500 mr-2"></i>Répartition Analytique des Dépenses</h3>
                            <div class="h-64"><canvas id="chart-depenses"></canvas></div>
                        </div>
                    </div>
                </div>

                <div id="view-preview-section" class="hidden flex-1 overflow-y-auto space-y-6 pr-1 custom-scrollbar">
                    <div class="bg-white/90 backdrop-blur-xs p-4 border border-slate-200 rounded-xl shadow-xs flex flex-col sm:flex-row sm:items-center justify-between gap-4">
                        <div class="flex items-center space-x-3">
                            <div class="bg-indigo-50 p-3 rounded-xl text-indigo-600 border border-indigo-100"><i class="fa-solid fa-truck-moving text-lg"></i></div>
                            <div>
                                <h3 class="text-sm font-bold text-slate-900">Rapport Individuel par Véhicule</h3>
                                <p class="text-xs text-slate-500">Marge nette réelle et CA Brut automatique calculés.</p>
                            </div>
                        </div>
                        <div class="flex items-center space-x-2">
                            <button onclick="exporterRapportCamionExcel()" class="bg-emerald-600 hover:bg-emerald-700 text-white font-bold text-xs px-3 py-2 rounded-xl shadow-sm transition flex items-center space-x-1.5 cursor-pointer">
                                <i class="fa-solid fa-file-excel"></i> <span>Exporter Rapport (Excel)</span>
                            </button>
                            <select id="preview-truck-selector" onchange="loadTruckPreviewReport()" class="bg-white border border-slate-200 rounded-xl px-4 py-2 text-xs font-semibold text-slate-700 shadow-xs focus:outline-none focus:border-indigo-500 min-w-56"></select>
                        </div>
                    </div>
                    <div class="grid grid-cols-1 lg:grid-cols-3 gap-6">
                        <div class="bg-white/90 backdrop-blur-xs border border-slate-200 rounded-xl shadow-xs p-4 h-fit space-y-4">
                            <div>
                                <h4 class="text-xs font-bold text-slate-400 uppercase tracking-wider border-b border-slate-100 pb-2 mb-3"><i class="fa-solid fa-circle-info text-indigo-500 mr-2"></i>Fiche Technique Étendue</h4>
                                <div id="truck-meta-box" class="space-y-2 text-xs"></div>
                            </div>
                            
                            <div class="pt-2">
                                <h4 class="text-xs font-bold text-slate-400 uppercase tracking-wider border-b border-slate-100 pb-2 mb-3"><i class="fa-solid fa-scale-balanced text-emerald-500 mr-2"></i>Rentabilité Individuelle Active</h4>
                                <div id="truck-financial-box" class="space-y-2 text-xs"></div>
                            </div>
                        </div>
                        <div class="bg-white/90 backdrop-blur-xs border border-slate-200 rounded-xl shadow-xs p-4 lg:col-span-2">
                            <h4 class="text-xs font-bold text-slate-400 uppercase tracking-wider border-b border-slate-100 pb-2 mb-3"><i class="fa-solid fa-file-invoice-dollar text-emerald-500 mr-2"></i>Voyages, Destinations & Livraisons</h4>
                            <div class="overflow-y-auto max-h-96 custom-scrollbar"><table class="w-full text-left text-xs" id="table-preview-voyages"></table></div>
                        </div>
                    </div>
                </div>

                <div id="view-chauffeur-preview-section" class="hidden flex-1 overflow-y-auto space-y-6 pr-1 custom-scrollbar">
                    <div class="bg-white/90 backdrop-blur-xs p-4 border border-slate-200 rounded-xl shadow-xs flex flex-col sm:flex-row sm:items-center justify-between gap-4">
                        <div class="flex items-center space-x-3">
                            <div class="bg-amber-50 p-3 rounded-xl text-amber-600 border border-amber-100"><i class="fa-solid fa-id-card text-lg"></i></div>
                            <div>
                                <h3 class="text-sm font-bold text-slate-900">Suivi d'Activité & Rémunération Chauffeur</h3>
                                <p class="text-xs text-slate-500">Visualisation des voyages, destinations, dépenses et déduction du coulage sur le salaire.</p>
                            </div>
                        </div>
                        <div class="flex items-center space-x-2">
                            <button onclick="exporterFicheChauffeurExcel()" class="bg-emerald-600 hover:bg-emerald-700 text-white font-bold text-xs px-3 py-2 rounded-xl shadow-sm transition flex items-center space-x-1.5 cursor-pointer">
                                <i class="fa-solid fa-file-excel"></i> <span>Exporter Fiche (Excel)</span>
                            </button>
                            <select id="preview-driver-selector" onchange="loadDriverPreviewReport()" class="bg-white border border-slate-200 rounded-xl px-4 py-2 text-xs font-semibold text-slate-700 shadow-xs focus:outline-none focus:border-indigo-500 min-w-56"></select>
                        </div>
                    </div>
                    <div class="grid grid-cols-1 lg:grid-cols-3 gap-6">
                        <div class="bg-white/90 backdrop-blur-xs border border-slate-200 rounded-xl shadow-xs p-4 h-fit">
                            <h4 class="text-xs font-bold text-slate-400 uppercase tracking-wider border-b border-slate-100 pb-2 mb-3"><i class="fa-solid fa-calculator text-amber-500 mr-2"></i>Décompte de Paie Analytique</h4>
                            <div id="driver-payroll-box" class="space-y-2 text-xs"></div>
                        </div>
                        <div class="bg-white/90 backdrop-blur-xs border border-slate-200 rounded-xl shadow-xs p-4 lg:col-span-2">
                            <h4 class="text-xs font-bold text-slate-400 uppercase tracking-wider border-b border-slate-100 pb-2 mb-3"><i class="fa-solid fa-route text-indigo-500 mr-2"></i>Historique des Missions et Coulages constatés</h4>
                            <div class="overflow-y-auto max-h-64 custom-scrollbar"><table class="w-full text-left text-xs" id="table-driver-voyages"></table></div>
                        </div>
                    </div>
                </div>

                <div id="view-configuration_systeme-section" class="hidden flex-1 overflow-y-auto space-y-6 pr-1 custom-scrollbar">
                    <div class="grid grid-cols-1 md:grid-cols-2 gap-6">
                        <div class="bg-white p-5 border border-slate-200 rounded-xl shadow-xs space-y-4">
                            <h3 class="text-xs font-bold text-slate-500 uppercase tracking-wider border-b border-slate-100 pb-2"><i class="fa-solid fa-palette text-indigo-500 mr-2"></i>Identité de la Structure</h3>
                            <div class="space-y-3">
                                <div class="flex flex-col space-y-1">
                                    <label class="text-[10px] font-bold text-slate-400 uppercase">Nom de la structure / Application</label>
                                    <input type="text" id="config-app-title" class="w-full border border-slate-200 rounded-lg px-3 py-1.5 text-xs focus:border-indigo-500">
                                </div>
                                <div class="flex flex-col space-y-1">
                                    <label class="text-[10px] font-bold text-slate-400 uppercase">Logo de l'entreprise (Fichier Image)</label>
                                    <input type="file" id="config-app-logo-file" accept="image/*" class="w-full text-xs border border-slate-200 rounded-lg p-1 bg-slate-50">
                                    <p class="text-[10px] text-slate-400 italic">Le logo sera redimensionné et sauvegardé automatiquement.</p>
                                </div>
                                <div class="flex space-x-2 pt-2">
                                    <button onclick="enregistrerConfigurationVisuelle()" class="bg-indigo-600 hover:bg-indigo-700 text-white font-semibold text-xs px-4 py-2 rounded-xl shadow-sm transition">Appliquer les modifications</button>
                                </div>
                            </div>
                        </div>
                        <div class="bg-white p-5 border border-slate-200 rounded-xl shadow-xs space-y-4">
                            <h3 class="text-xs font-bold text-slate-500 uppercase tracking-wider border-b border-slate-100 pb-2"><i class="fa-solid fa-database text-violet-500 mr-2"></i>Sauvegarde Globale de Sécurité (BD)</h3>
                            <p class="text-xs text-slate-500 leading-relaxed">Sauvegardez l'intégralité de vos registres locaux (données, utilisateurs, historique) dans un fichier externe sécurisé ou restaurez une ancienne sauvegarde.</p>
                            <div class="flex flex-col sm:flex-row gap-3 pt-2">
                                <button onclick="sauvegarderBaseComplete()" class="flex-1 bg-violet-600 hover:bg-violet-700 text-white font-bold text-xs px-4 py-3 rounded-xl shadow-md transition flex items-center justify-center space-x-2">
                                    <i class="fa-solid fa-download"></i> <span>Exporter la base (Fichier .json)</span>
                                </button>
                                <label class="flex-1 bg-slate-900 hover:bg-slate-800 text-white font-bold text-xs px-4 py-3 rounded-xl shadow-md transition flex items-center justify-center space-x-2 cursor-pointer text-center">
                                    <i class="fa-solid fa-upload"></i> <span>Importer une sauvegarde</span>
                                    <input type="file" id="import-database-file" accept=".json" onchange="restaurerBaseComplete(event)" class="hidden">
                                </label>
                            </div>
                        </div>
                    </div>
                </div>

                <div id="view-table-section" class="hidden flex-1 bg-white/90 backdrop-blur-xs border border-slate-200 rounded-xl shadow-xs overflow-hidden flex flex-col">
                    <div class="flex-1 overflow-auto custom-scrollbar">
                        <table class="w-full border-collapse text-left text-xs text-slate-600" id="data-table"></table>
                    </div>
                </div>
            </div>
        </main>
    </div>

    <div id="form-modal" class="hidden fixed inset-0 bg-slate-900/40 backdrop-blur-xs flex items-center justify-center p-4 z-50">
        <div class="bg-white rounded-2xl border border-slate-200 shadow-xl max-w-lg w-full p-6 flex flex-col space-y-4">
            <div class="flex items-center justify-between border-b border-slate-100 pb-3">
                <h3 id="modal-form-title" class="font-bold text-slate-900 text-sm flex items-center"></h3>
                <button onclick="fermerFormulaire()" class="text-slate-400 hover:text-slate-600"><i class="fa-solid fa-xmark"></i></button>
            </div>
            <div id="modal-error-msg" class="hidden text-xs font-semibold bg-rose-50 text-rose-600 border border-rose-100 p-3 rounded-xl flex items-center space-x-2">
                <i class="fa-solid fa-triangle-exclamation shrink-0"></i><span id="modal-error-text"></span>
            </div>
            <input type="hidden" id="edit-row-index" value="">
            <form id="dynamic-form" onsubmit="enregistrerDonnee(event)" class="space-y-3 max-h-[60vh] overflow-y-auto pr-1 custom-scrollbar"></form>
            <div class="flex items-center justify-end space-x-2 pt-2 border-t border-slate-100">
                <button type="button" onclick="fermerFormulaire()" class="px-4 py-2 bg-slate-100 text-slate-700 font-semibold text-xs rounded-xl hover:bg-slate-200">Annuler</button>
                <button type="submit" form="dynamic-form" class="px-4 py-2 bg-indigo-600 text-white font-semibold text-xs rounded-xl hover:bg-indigo-700">Sauvegarder</button>
            </div>
        </div>
    </div>

    <script>
        const DONNEES_SOURCE_EXCEL = {
            "BD_Camions": [
                ["ID Camion", "Nom du Véhicule", "Immatriculation", "Marque", "Destination par défaut", "Produits transportés", "Capacité (L/T)", "Prix Unitaire Transport", "Chiffre d'Affaires Brut Prévisionnel", "Seuil Vidange (Voyages)"],
                ["1", "ST1", "11-JJ-4532", "Scania", "Ouagadougou", "Super", "35000", "20", "700000", "2"],
                ["2", "ST2", "11-KK-9811", "Volvo", "Bobo-Dioulasso", "Gazole", "45000", "18", "810000", "3"],
                ["3", "Mercedes Axor", "12-LL-0044", "Mercedes", "Koudougou", "DDO", "40000", "19", "760000", "2"]
            ],
            "BD_Voyages": [
                ["ID Voyage", "Date", "Camion", "Chauffeur", "Destination", "N° du Bon", "Quantité Dépotée", "Date de Dépotage", "Taux de Freinte (%)", "Quantité après Freinte", "Prix du Produit", "Montant à Déduire (Coulage)", "Frais Carburant (XOF)", "Autres Frais Route (XOF)", "Statut du Voyage"],
                ["V-2026-001", "2026-05-13", "ST1", "KABORE", "Ouagadougou", "BON-9981", "34800", "2026-05-14", "0.5", "34626", "650", "113100", "250000", "45000", "Terminé"],
                ["V-2026-002", "2026-05-14", "ST2", "DIARRA", "Bobo-Dioulasso", "BON-9982", "44900", "2026-05-16", "0.2", "44810", "650", "58500", "210000", "35000", "En cours"]
            ],
            "BD_Dépenses": [
                ["ID Dépense", "Date", "Camion", "Type de dépense", "Montant (XOF)", "Description"],
                ["DEP-001", "2026-05-14", "ST1", "Carburant", "250000", "Trajet Ouagadougou"],
                ["DEP-002", "2026-05-16", "ST2", "Péage", "35000", "Frais de route aller-retour"]
            ],
            "BD_Maintenance": [
                ["ID Intervention", "Date", "Camion", "Type de maintenance", "Prestataire", "Coût Total (XOF)"],
                ["MNT-001", "2026-05-10", "ST1", "Vidange Moteur", "Garage Central", "85000"]
            ],
            "BD_Chauffeurs": [
                ["ID Chauffeur", "Prénom", "Nom", "Téléphone", "Statut", "Salaire de Base (XOF)"],
                ["1", "Yacouba", "KABORE", "+226 70 00 00 01", "Actif", "250000"],
                ["2", "Ibrahim", "DIARRA", "+226 76 00 00 02", "Actif", "230000"],
                ["3", "Moussa", "OUEDRAOGO", "+226 64 00 00 03", "Actif", "240000"]
            ],
            "Gestion_Utilisateurs": [
                ["Identifiant", "Mot de Passe", "Nom de l'Agent", "Droits d'accès", "Missions / Tâches"],
                ["admin", "siberim2026", "Aboubacar Komi", "all", "Supervision globale de la flotte et validation financière"],
                ["visiteur", "siberim123", "Agent Traitante", "dashboard, BD_Camions", "Consultation des registres logistiques et extraction de rapports"]
            ],
            "Historique_Mouvements": [
                ["Horodatage", "Utilisateur", "Action", "Registre", "Détail de la modification"]
            ]
        };

        let appData = {};
        let activeModule = "dashboard";
        let perfChart = null, expChart = null;
        let activeSessionUserRole = "visiteur"; 
        let currentConnectedUser = "visiteur";
        let currentConnectedUserRights = "";
        let fileHandleAutoSave = null; // Contiendra la référence vers le fichier local de l'ordinateur

        const LISTE_DEPENSES = ["Carburant", "Péage", "Huile & Lubrifiant", "Frais de Route / Chauffeur", "Assurance", "Taxe / Vignette", "Repas / Découché", "Autre Charge"];
        const LISTE_MAINTENANCES = ["Vidange Moteur", "Remplacement Pneus", "Système de Freinage", "Suspension / Amortisseurs", "Électricité / Batterie", "Révision Générale"];

        window.addEventListener('DOMContentLoaded', () => {
            // Charger la configuration visuelle
            appliquerConfigurationVisuelle();

            const cachedData = localStorage.getItem("SIBERIM_NETWORK_DB");
            if (cachedData) {
                appData = JSON.parse(cachedData);
                // Correction à la volée de la structure existante locale si l'entête n'a pas 10 colonnes
                if (appData["BD_Camions"] && appData["BD_Camions"][0].length === 9) {
                    appData["BD_Camions"][0].push("Seuil Vidange (Voyages)");
                    for(let i = 1; i < appData["BD_Camions"].length; i++) {
                        appData["BD_Camions"][i].push("2"); // Seuil par défaut
                    }
                    localStorage.setItem("SIBERIM_NETWORK_DB", JSON.stringify(appData));
                }
            } else {
                appData = JSON.parse(JSON.stringify(DONNEES_SOURCE_EXCEL));
                localStorage.setItem("SIBERIM_NETWORK_DB", JSON.stringify(appData));
            }
            
            window.addEventListener('storage', (e) => {
                if (e.key === "SIBERIM_NETWORK_DB" && e.newValue) {
                    appData = JSON.parse(e.newValue);
                    document.getElementById('sync-indicator').innerHTML = `<span class="w-2 h-2 rounded-full bg-emerald-500 animate-ping mr-2"></span> Flux Synchronisé`;
                    setTimeout(() => {
                        document.getElementById('sync-indicator').innerHTML = `<span class="w-2 h-2 rounded-full bg-emerald-500 animate-pulse mr-2"></span> Synchronisé`;
                    }, 2000);
                    selectView(activeModule);
                    populateTruckAndDriverSelectors();
                }
            });

            const sessionUser = sessionStorage.getItem("SIBERIM_SESSION_USER");
            if (sessionUser && verifierUtilisateurDansBase(sessionUser)) {
                document.getElementById('login-screen').classList.add('hidden');
                initialiserApplication(sessionUser);
            }
        });

        // Fonction centrale de mise à jour de la base et de sauvegarde transparente automatique
        async function persisterDonneesEtSauvegarderAutomatiquement() {
            localStorage.setItem("SIBERIM_NETWORK_DB", JSON.stringify(appData));

            try {
                if (!fileHandleAutoSave) {
                    if (window.showSaveFilePicker) {
                        const options = {
                            suggestedName: `SIBERIM_AUTOSAVE_LIVE.json`,
                            types: [{
                                description: 'Base de données SIBERIM (JSON)',
                                accept: {'application/json': ['.json']},
                            }],
                        };
                        fileHandleAutoSave = await window.showSaveFilePicker(options);
                    }
                }

                if (fileHandleAutoSave) {
                    const writable = await fileHandleAutoSave.createWritable();
                    await writable.write(JSON.stringify(appData, null, 4));
                    await writable.close();
                    
                    const syncIndicator = document.getElementById('sync-indicator');
                    if (syncIndicator) {
                        syncIndicator.innerHTML = `<span class="w-2 h-2 rounded-full bg-indigo-500 animate-ping mr-2"></span> HDD Sync OK`;
                        setTimeout(() => {
                            syncIndicator.innerHTML = `<span class="w-2 h-2 rounded-full bg-emerald-500 animate-pulse mr-2"></span> Synchronisé`;
                        }, 1500);
                    }
                }
            } catch (err) {
                console.warn("L'écriture automatique sur le disque dur a été annulée ou requiert une ré-initialisation.", err);
            }
        }

        // Fonctions de Personnalisation Visuelle & Sauvegarde de Base
        function appliquerConfigurationVisuelle() {
            const savedTitle = localStorage.getItem("APP_CUSTOM_TITLE") || "SIBERIM AUTO";
            const savedLogo = localStorage.getItem("APP_CUSTOM_LOGO");

            document.getElementById('login-app-title').innerText = savedTitle;
            document.getElementById('main-app-title').innerText = savedTitle;
            document.getElementById('login-footer-title').innerHTML = `${savedTitle} Logistique &copy; 2026`;
            document.getElementById('config-app-title').value = savedTitle;

            if (savedLogo) {
                document.getElementById('login-app-logo').src = savedLogo;
                document.getElementById('app-logo').src = savedLogo;
                document.documentElement.style.setProperty('--watermark-url', `url('${savedLogo}')`);
                
                const loginBg = document.querySelector('.login-bg-watermark');
                if(loginBg) loginBg.style.backgroundImage = `url('${savedLogo}')`;
            }
        }

        function enregistrerConfigurationVisuelle() {
            const titleInput = document.getElementById('config-app-title').value.trim();
            const logoFile = document.getElementById('config-app-logo-file').files[0];

            if(titleInput) {
                localStorage.setItem("APP_CUSTOM_TITLE", titleInput);
            }

            if(logoFile) {
                const reader = new FileReader();
                reader.onload = function(e) {
                    localStorage.setItem("APP_CUSTOM_LOGO", e.target.result);
                    appliquerConfigurationVisuelle();
                    alert("Personnalisation enregistrée et synchronisée avec succès !");
                };
                reader.readAsDataURL(logoFile);
            } else {
                appliquerConfigurationVisuelle();
                alert("Nom de la structure mis à jour avec succès !");
            }
        }

        function sauvegarderBaseComplete() {
            const dataStr = "data:text/json;charset=utf-8," + encodeURIComponent(JSON.stringify(appData, null, 4));
            const downloadAnchor = document.createElement('a');
            const dateStr = new Date().toISOString().split('T')[0];
            const appTitle = localStorage.getItem("APP_CUSTOM_TITLE") || "SIBERIM_AUTO";
            
            downloadAnchor.setAttribute("href", dataStr);
            downloadAnchor.setAttribute("download", `SAUVEGARDE_BASE_${appTitle.replace(/\s+/g, '_').toUpperCase()}_${dateStr}.json`);
            document.body.appendChild(downloadAnchor);
            downloadAnchor.click();
            downloadAnchor.remove();
            ajouterLogMouvement(currentConnectedUser, "Sauvegarde", "Système", "Export complet de la base de données au format JSON.");
        }

        function restaurerBaseComplete(event) {
            const file = event.target.files[0];
            if (!file) return;

            if(confirm("⚠️ ATTENTION : L'importation de ce fichier écrasera toutes vos données actuelles sur ce navigateur. Voulez-vous continuer ?")) {
                const reader = new FileReader();
                reader.onload = function(e) {
                    try {
                        const importedData = JSON.parse(e.target.result);
                        
                        if(importedData["BD_Camions"] && importedData["BD_Voyages"] && importedData["Gestion_Utilisateurs"]) {
                            appData = importedData;
                            persisterDonneesEtSauvegarderAutomatiquement();
                            ajouterLogMouvement(currentConnectedUser, "Restauration", "Système", "Importation complète d'une sauvegarde externe.");
                            alert("Base de données restaurée avec succès ! L'application va se recharger.");
                            location.reload();
                        } else {
                            alert("Erreur : Le fichier sélectionné ne semble pas être une base de données valide pour cette application.");
                        }
                    } catch(err) {
                        alert("Erreur de lecture du fichier JSON.");
                    }
                };
                reader.readAsText(file);
            }
            event.target.value = ""; 
        }

        function aAccesAuModule(module) {
            if (currentConnectedUserRights === "all" || currentConnectedUser === "admin") return true;
            const authorizedMods = currentConnectedUserRights.split(',').map(s => s.trim());
            return authorizedMods.includes(module);
        }

        function verifierUtilisateurDansBase(username) {
            const users = appData["Gestion_Utilisateurs"] || DONNEES_SOURCE_EXCEL["Gestion_Utilisateurs"];
            for(let i = 1; i < users.length; i++) {
                if(users[i][0].toLowerCase() === username.toLowerCase()) {
                    currentConnectedUserRights = users[i][3];
                    activeSessionUserRole = (users[i][3] === 'all' || users[i][0] === 'admin') ? "administrateur" : "visiteur";
                    currentConnectedUser = users[i][0];
                    return users[i];
                }
            }
            return null;
        }

        function handleLogin(event) {
            event.preventDefault();
            const userIn = document.getElementById('login-username').value.trim().toLowerCase();
            const passIn = document.getElementById('login-password').value;
            const userRow = verifierUtilisateurDansBase(userIn);
            
            if (userRow && userRow[1] === passIn) {
                sessionStorage.setItem("SIBERIM_SESSION_USER", userIn);
                document.getElementById('login-screen').classList.add('hidden');
                initialiserApplication(userIn);
                ajouterLogMouvement(userIn, "Connexion", "Session", "L'utilisateur s'est connecté au poste distant");
            } else {
                document.getElementById('login-error').classList.remove('hidden');
            }
        }

        function handleLogout() {
            ajouterLogMouvement(currentConnectedUser, "Déconnexion", "Session", "Fermeture de la session de travail");
            sessionStorage.removeItem("SIBERIM_SESSION_USER");
            location.reload();
        }

        function ajouterLogMouvement(user, action, register, detail) {
            const now = new Date();
            const timestamp = now.toLocaleDateString('fr-FR') + " " + now.toLocaleTimeString('fr-FR');
            if(!appData["Historique_Mouvements"]) appData["Historique_Mouvements"] = [["Horodatage", "Utilisateur", "Action", "Registre", "Détail de la modification"]];
            appData["Historique_Mouvements"].push([timestamp, user, action, register, detail]);
            persisterDonneesEtSauvegarderAutomatiquement();
        }

        function initialiserApplication(username) {
            const userRow = verifierUtilisateurDansBase(username);
            document.getElementById('current-user-name').innerText = userRow[2] + ` (${activeSessionUserRole})`;

            buildSidebarSheets();
            populateTruckAndDriverSelectors();
            
            appliquerRestrictionsDroits();
            
            if (currentConnectedUserRights !== "all" && currentConnectedUserRights !== "") {
                const authorizedMods = currentConnectedUserRights.split(',').map(s => s.trim());
                if (!authorizedMods.includes('dashboard') && authorizedMods.length > 0) {
                    selectView(authorizedMods[0]);
                    return;
                }
            }
            selectView('dashboard');
        }

        function aplicarRestrictionsDroits() {
            if (currentConnectedUserRights === "all" || currentConnectedUserRights === "") return;
            
            const authorizedMods = currentConnectedUserRights.split(',').map(s => s.trim());
            const viewsCheck = ['dashboard', 'preview', 'chauffeur_preview', 'Historique_Mouvements', 'configuration_systeme'];
            
            viewsCheck.forEach(view => {
                if (!authorizedMods.includes(view)) {
                    const btn = document.getElementById(`btn-view-${view}`);
                    if (btn) {
                        btn.classList.add('opacity-40', 'cursor-not-allowed');
                        btn.title = "Accès non autorisé";
                        btn.onclick = (e) => {
                            e.preventDefault();
                            e.stopPropagation();
                            alert("Accès refusé : Vous ne possédez pas les autorisations pour ce module.");
                            return false;
                        };
                    }
                }
            });

            Object.keys(appData).forEach(sheet => {
                if(sheet === "Historique_Mouvements") return;
                if (!authorizedMods.includes(sheet)) {
                    const btnSheet = document.getElementById(`btn-view-${sheet}`);
                    if (btnSheet) {
                        btnSheet.classList.add('opacity-40', 'cursor-not-allowed');
                        btnSheet.title = "Accès non autorisé";
                        btnSheet.onclick = (e) => {
                            e.preventDefault();
                            e.stopPropagation();
                            alert("Accès refusé : Vous ne possédez pas les autorisations pour ce registre.");
                            return false;
                        };
                    }
                }
            });
        }

        function buildSidebarSheets() {
            const container = document.getElementById('excel-sheets-container');
            container.innerHTML = "";
            Object.keys(appData).forEach(sheet => {
                if(sheet === "Historique_Mouvements") return;
                const btn = document.createElement('button');
                btn.className = "view-btn w-full text-left flex items-center space-x-3 px-3 py-2 rounded-lg text-xs font-medium text-slate-400 hover:bg-slate-800 hover:text-slate-200";
                btn.id = `btn-view-${sheet}`;
                btn.innerHTML = `<i class="fa-solid fa-table border border-slate-700 p-1 rounded text-slate-500"></i> <span class="truncate">${sheet === 'Gestion_Utilisateurs' ? 'Gestion Utilisateurs 👥' : sheet}</span>`;
                btn.onclick = () => selectView(sheet);
                container.appendChild(btn);
            });
        }

        function populateTruckAndDriverSelectors() {
            const selectorT = document.getElementById('preview-truck-selector');
            if(selectorT) selectorT.innerHTML = "";
            const camions = appData["BD_Camions"] || [];
            for(let i=1; i<camions.length; i++) {
                const opt = document.createElement('option'); opt.value = camions[i][1]; opt.innerText = camions[i][1] + " ("+camions[i][2]+")";
                if(selectorT) selectorT.appendChild(opt);
            }

            const selectorD = document.getElementById('preview-driver-selector');
            if(selectorD) selectorD.innerHTML = "";
            const chauffeurs = appData["BD_Chauffeurs"] || [];
            for(let i=1; i<chauffeurs.length; i++) {
                const opt = document.createElement('option'); opt.value = chauffeurs[i][2]; opt.innerText = chauffeurs[i][1] + " " + chauffeurs[i][2];
                if(selectorD) selectorD.appendChild(opt);
            }
        }

        function isDateInSelectedRange(strDate) {
            if (!strDate) return true;
            const startInput = document.getElementById('filter-start-date').value;
            const endInput = document.getElementById('filter-end-date').value;
            if (!startInput && !endInput) return true;
            const cellDate = new Date(strDate);
            if (isNaN(cellDate.getTime())) return true;
            if (startInput && cellDate < new Date(startInput)) return false;
            if (endInput && cellDate > new Date(endInput)) return false;
            return true;
        }

        function clearDateFilters() {
            document.getElementById('filter-start-date').value = "";
            document.getElementById('filter-end-date').value = "";
            triggerGlobalRefresh();
        }

        function triggerGlobalRefresh() { selectView(activeModule); }

        function verifierAlertesVidange() {
            const alertZone = document.getElementById('vidange-alert-zone');
            alertZone.innerHTML = "";
            alertZone.classList.add('hidden');

            const camions = appData["BD_Camions"] || [];
            const voyages = appData["BD_Voyages"] || [];
            const maintenances = appData["BD_Maintenance"] || [];
            let camionsEnAlerte = [];

            for(let i = 1; i < camions.length; i++) {
                const codeCamion = camions[i][1];
                // Récupération dynamique du seuil paramétré pour ce camion (index 9)
                let seuilVoyages = parseFloat(camions[i][9]) || 2; 
                
                let dateDerniereVidange = new Date("1970-01-01");
                for(let m = 1; m < maintenances.length; m++) {
                    if(maintenances[m][2] === codeCamion && maintenances[m][3] === "Vidange Moteur") {
                        let dateMnt = new Date(maintenances[m][1]);
                        if(!isNaN(dateMnt.getTime()) && dateMnt > dateDerniereVidange) {
                            dateDerniereVidange = dateMnt;
                        }
                    }
                }

                let compteurVoyages = 0;
                for(let v = 1; v < voyages.length; v++) {
                    if(voyages[v][2] === codeCamion) {
                        let dateVoyage = new Date(voyages[v][1]);
                        if(!isNaN(dateVoyage.getTime()) && dateVoyage > dateDerniereVidange) {
                            compteurVoyages++;
                        }
                    }
                }

                // Utilisation du seuil personnalisé à la place de la valeur fixe 2
                if(compteurVoyages >= seuilVoyages) {
                    camionsEnAlerte.push({ nom: codeCamion, immat: camions[i][2], count: compteurVoyages, seuil: seuilVoyages });
                }
            }

            if(camionsEnAlerte.length > 0) {
                let alertHTML = `
                    <div class="bg-red-600 text-white border border-red-700 px-4 py-3 rounded-xl shadow-lg flex flex-col space-y-2 animate-pulse">
                        <div class="flex items-center space-x-2 font-black text-xs uppercase tracking-wider">
                            <i class="fa-solid fa-triangle-exclamation text-base"></i>
                            <span>🚨 ALERTE ROUGE CRITIQUE : MAINTENANCE PRÉVENTIVE REQUISE (VIDANGE MOTEUR)</span>
                        </div>
                        <div class="text-xs font-medium bg-red-700/40 p-2.5 rounded-lg space-y-1">
                `;
                camionsEnAlerte.forEach(c => {
                    alertHTML += `<p>&bull; Le camion <span class="font-black">${c.nom}</span> [${c.immat}] totalise <span class="underline font-bold">${c.count} voyages</span> (Seuil critique fixé à : ${c.seuil} voyages) depuis sa dernière vidange moteur.</p>`;
                });
                alertHTML += `</div></div>`;
                alertZone.innerHTML = alertHTML;
                alertZone.classList.remove('hidden');
            }
        }

        function selectView(viewName) {
            if (currentConnectedUserRights !== "all" && currentConnectedUserRights !== "") {
                const authorizedMods = currentConnectedUserRights.split(',').map(s => s.trim());
                if (!authorizedMods.includes(viewName)) {
                    return false;
                }
            }

            activeModule = viewName;
            document.querySelectorAll('.view-btn').forEach(btn => {
                if(btn.id === `btn-view-${viewName}`) {
                    btn.className = "view-btn w-full text-left flex items-center space-x-3 px-3 py-2.5 rounded-lg text-xs font-semibold bg-indigo-600 text-white shadow-xs";
                } else {
                    if (btn.classList.contains('opacity-40')) {
                        btn.className = "view-btn w-full text-left flex items-center space-x-3 px-3 py-2 rounded-lg text-xs font-medium text-slate-400 opacity-40 cursor-not-allowed";
                    } else {
                        btn.className = "view-btn w-full text-left flex items-center space-x-3 px-3 py-2 rounded-lg text-xs font-medium text-slate-400 hover:bg-slate-800 hover:text-slate-200 transition";
                    }
                }
            });

            const dash = document.getElementById('view-dashboard-section');
            const prev = document.getElementById('view-preview-section');
            const drvPrev = document.getElementById('view-chauffeur-preview-section');
            const configSect = document.getElementById('view-configuration_systeme-section');
            const tableSect = document.getElementById('view-table-section');
            const searchBox = document.getElementById('search-container');
            const addBtn = document.getElementById('btn-add-row');
            const alertZone = document.getElementById('vidange-alert-zone');
            const exportExcelBtn = document.getElementById('btn-export-excel');

            dash.classList.add('hidden'); prev.classList.add('hidden'); drvPrev.classList.add('hidden'); configSect.classList.add('hidden');
            tableSect.classList.add('hidden'); searchBox.classList.add('hidden'); addBtn.classList.add('hidden'); alertZone.classList.add('hidden');
            exportExcelBtn.classList.add('hidden');

            verifierAlertesVidange();

            if(viewName === 'dashboard') {
                dash.classList.remove('hidden');
                document.getElementById('page-title').innerText = "Tableau de Bord Logistique & Financier";
                document.getElementById('page-desc').innerText = "Suivi de la rentabilité analytique de votre entreprise.";
                renderFinancialDashboard();
            } else if(viewName === 'preview') {
                prev.classList.remove('hidden');
                document.getElementById('page-title').innerText = "Analyse Précise par Véhicule";
                document.getElementById('page-desc').innerText = "Fiche technique complète, destinations et marges d'exploitation.";
                loadTruckPreviewReport();
            } else if(viewName === 'chauffeur_preview') {
                drvPrev.classList.remove('hidden');
                document.getElementById('page-title').innerText = "Activité et Paie des Chauffeurs";
                document.getElementById('page-desc').innerText = "Consultez les voyages, les coulages et les retenues analytiques.";
                loadDriverPreviewReport();
            } else if(viewName === 'configuration_systeme') {
                configSect.classList.remove('hidden');
                document.getElementById('page-title').innerText = "Personnalisation Visuelle & Sauvegarde Réseau";
                document.getElementById('page-desc').innerText = "Modifiez le logo, changez le nom de l'application et exportez vos données.";
            } else {
                tableSect.classList.remove('hidden'); searchBox.classList.remove('hidden');
                exportExcelBtn.classList.remove('hidden');
                
                if (aAccesAuModule(viewName) && viewName !== "Historique_Mouvements") addBtn.classList.remove('hidden');
                
                document.getElementById('page-title').innerText = viewName === 'Gestion_Utilisateurs' ? 'Gestion Utilisateurs 👥' : viewName.replace("_", " ");
                document.getElementById('page-desc').innerText = `Registre complet partagé sur le réseau multiposte.`;
                renderExcelTable(appData[viewName], document.getElementById('db-search').value);
            }
            calculateFinancialKPIs();
        }

        function exporterVersExcel() {
            if (!appData[activeModule] || appData[activeModule].length === 0) return;
            
            const dataToExport = [];
            const matrix = appData[activeModule];
            const filterText = document.getElementById('db-search').value.toLowerCase();
            const dateColIdx = matrix[0].findIndex(h => h.toLowerCase() === "date" || h.toLowerCase() === "horodatage");

            dataToExport.push(matrix[0]);

            for(let i = 1; i < matrix.length; i++) {
                if(filterText && !matrix[i].join(" ").toLowerCase().includes(filterText)) continue;
                if(dateColIdx !== -1 && !isDateInSelectedRange(matrix[i][dateColIdx])) continue;
                dataToExport.push(matrix[i]);
            }

            const wb = XLSX.utils.book_new();
            const ws = XLSX.utils.aoa_to_sheet(dataToExport);
            XLSX.utils.book_append_sheet(wb, ws, activeModule.substring(0, 31));
            XLSX.writeFile(wb, `${activeModule}_EXPORT_${new Date().toISOString().split('T')[0]}.xlsx`);
        }

        function exporterRapportCamionExcel() {
            const truckName = document.getElementById('preview-truck-selector').value;
            if(!truckName) return;

            const camions = appData["BD_Camions"];
            let dataCamion = camions.find(c => c[1] === truckName);
            const voyages = appData["BD_Voyages"] || [];
            const appTitle = localStorage.getItem("APP_CUSTOM_TITLE") || "SIBERIM AUTO";
            
            let dataRows = [
                [`RAPPORT ANALYTIQUE DE SUIVI DE VÉHICULE - ${appTitle.toUpperCase()} 2026`],
                ["Généré le : " + new Date().toLocaleString('fr-FR')],
                [],
                ["--- FICHE TECHNIQUE DU CAMION ---"]
            ];

            if(dataCamion) {
                camions[0].forEach((label, idx) => {
                    dataRows.push([label, dataCamion[idx]]);
                });
            }

            let totalVoyagesDuCamion = voyages.filter(v => v[2] === truckName).length;
            dataRows.push(["Nombre total de voyages", totalVoyagesDuCamion]);
            dataRows.push([], ["--- LISTE DES VOYAGES ET MARGES ASSOCIES ---"]);
            
            dataRows.push(["ID Voyage", "Date", "Destination", "CA Réel (XOF)", "Charges Route (XOF)", "Coulage Déduit (XOF)", "Statut"]);

            let caIndividuelTotal = 0; let chargesVoyagesTotal = 0; let coulageIndividuelTotal = 0;

            for(let i=1; i<voyages.length; i++) {
                if(voyages[i][2] === truckName) {
                    let caBrut = parseFloat(voyages[i][6] || 0) * parseFloat(voyages[i][10] || 0);
                    let carb = parseFloat(voyages[i][12] || 0);
                    let route = parseFloat(voyages[i][13] || 0);
                    let coulage = parseFloat(voyages[i][11] || 0);
                    
                    caIndividuelTotal += caBrut;
                    chargesVoyagesTotal += (carb + route);
                    coulageIndividuelTotal += coulage;

                    dataRows.push([voyages[i][0], voyages[i][1], voyages[i][4], caBrut, (carb + route), coulage, voyages[i][14]]);
                }
            }

            let depensesDirectesTotal = 0;
            const depenses = appData["BD_Dépenses"] || [];
            depenses.forEach((dep, dIdx) => {
                if(dIdx > 0 && dep[2] === truckName && dep[3] !== "Carburant") depensesDirectesTotal += parseFloat(dep[4] || 0);
            });
            const maintenances = appData["BD_Maintenance"] || [];
            maintenances.forEach((mnt, mIdx) => {
                if(mIdx > 0 && mnt[2] === truckName) depensesDirectesTotal += parseFloat(mnt[5] || 0);
            });

            let totalChargesCamion = chargesVoyagesTotal + coulageIndividuelTotal + depensesDirectesTotal;
            let margeNetteCamion = caIndividuelTotal - totalChargesCamion;

            dataRows.push([], ["--- SYNTHÈSE FINANCIÈRE CONSOLIDE ---"]);
            dataRows.push(["Chiffre d'Affaires Brut Cumulé", caIndividuelTotal + " XOF"]);
            dataRows.push(["Charges Générales de Route", chargesVoyagesTotal + " XOF"]);
            dataRows.push(["Pertes Coulage Constatées", coulageIndividuelTotal + " XOF"]);
            dataRows.push(["Maintenance & Ateliers Directs", depensesDirectesTotal + " XOF"]);
            dataRows.push(["MARGE NETTE D'EXPLOITATION", margeNetteCamion + " XOF"]);

            const wb = XLSX.utils.book_new();
            const ws = XLSX.utils.aoa_to_sheet(dataRows);
            XLSX.utils.book_append_sheet(wb, ws, "Suivi_" + truckName);
            XLSX.writeFile(wb, `Rapport_Analytique_${truckName}_2026.xlsx`);
        }

        function exporterFicheChauffeurExcel() {
            const driverName = document.getElementById('preview-driver-selector').value;
            if(!driverName) return;

            const chauffeurs = appData["BD_Chauffeurs"];
            let fChauffeur = chauffeurs.find(d => d[2] === driverName);
            if(!fChauffeur) return;

            let salaireDeBase = parseFloat(fChauffeur[5] || 200000);
            const voyages = appData["BD_Voyages"] || [];

            let dataRows = [
                ["FICHE COMPLÈTE & CALCUL DE REMUNERATION CHAUFFEUR"],
                ["Généré le : " + new Date().toLocaleString('fr-FR')],
                [],
                ["Prénom & Nom", fChauffeur[1] + " " + fChauffeur[2]],
                ["Téléphone", fChauffeur[3]],
                ["Statut Agent", fChauffeur[4]],
                [],
                ["--- ENREGISTREMENTS DES MISSIONS & RETENUES DE COULAGE ---"],
                ["ID Voyage", "Destination", "N° Bon", "Quantité Dépotée", "Coulage Déduit (XOF)", "Statut Voyage"]
            ];

            let totalCoulageDeduire = 0; let voyagesCount = 0;

            for(let i=1; i<voyages.length; i++) {
                if(voyages[i][3] === driverName) {
                    voyagesCount++;
                    let coulageVal = parseFloat(voyages[i][11] || 0);
                    totalCoulageDeduire += coulageVal;
                    dataRows.push([voyages[i][0], voyages[i][4], voyages[i][5], voyages[i][6], coulageVal, voyages[i][14]]);
                }
            }

            let netAPayer = salaireDeBase - totalCoulageDeduire;
            dataRows.push([], ["--- TRAITEMENT DE LA PAIE ANALYTIQUE ---"]);
            dataRows.push(["Nombre total de missions accomplies", voyagesCount]);
            dataRows.push(["Salaire Mensuel Fixe Brut", salaireDeBase + " XOF"]);
            dataRows.push(["Retenues cumulées sur Coulage Flotte", totalCoulageDeduire + " XOF"]);
            dataRows.push(["NET NET À PAYER CALCULÉ", netAPayer + " XOF"]);

            const wb = XLSX.utils.book_new();
            const ws = XLSX.utils.aoa_to_sheet(dataRows);
            XLSX.utils.book_append_sheet(wb, ws, "Paie_" + driverName);
            XLSX.writeFile(wb, `Fiche_Paie_Chauffeur_${driverName}_2026.xlsx`);
        }

        function calculateFinancialKPIs() {
            const grid = document.getElementById('kpi-grid');
            if(!grid) return;
            grid.innerHTML = "";
            let totalCA = 0, totalCharges = 0;

            const voyages = appData["BD_Voyages"] || [];
            for(let i=1; i<voyages.length; i++) {
                if (isDateInSelectedRange(voyages[i][1])) {
                    let caReel = parseFloat(voyages[i][6] || 0) * parseFloat(voyages[i][10] || 0);
                    if(caReel === 0) caReel = parseFloat(voyages[i][12] || 0) * 1.5;
                    totalCA += caReel;
                    totalCharges += (parseFloat(voyages[i][12] || 0) + parseFloat(voyages[i][13] || 0) + parseFloat(voyages[i][11] || 0));
                }
            }

            let margeGlobale = totalCA - totalCharges;
            const kpis = [
                { title: "Chiffre d'Affaires Brut", value: `${Math.round(totalCA).toLocaleString('fr-FR')} XOF`, desc: "Période active", icon: "fa-file-invoice-dollar", color: "text-indigo-600 bg-indigo-50" },
                { title: "Charges Consolides", value: `${Math.round(totalCharges).toLocaleString('fr-FR')} XOF`, desc: "Route + Coulage", icon: "fa-receipt", color: "text-rose-600 bg-rose-50" },
                { title: "Marge d'Exploitation", value: `${Math.round(margeGlobale).toLocaleString('fr-FR')} XOF`, desc: "Bénéfice net", icon: "fa-scale-balanced", color: "text-emerald-600 bg-emerald-50" },
                { title: "Taux d'Efficacité", value: totalCA > 0 ? `${Math.round((margeGlobale / totalCA) * 100)} %` : "0 %", desc: "Rentabilité Flotte", icon: "fa-percent", color: "text-amber-600 bg-amber-50" }
            ];

            kpis.forEach(k => {
                grid.innerHTML += `
                    <div class="bg-white/95 backdrop-blur-xs p-4 border border-slate-200 rounded-xl shadow-xs flex items-center space-x-4">
                        <div class="p-3 rounded-xl ${k.color} shrink-0"><i class="fa-solid ${k.icon} text-sm"></i></div>
                        <div class="overflow-hidden">
                            <p class="text-[10px] font-bold text-slate-400 uppercase tracking-wider truncate">${k.title}</p>
                            <p class="text-base font-bold text-slate-900 tracking-tight">${k.value}</p>
                            <p class="text-[10px] text-slate-500 truncate">${k.desc}</p>
                        </div>
                    </div>`;
            });
        }

        function renderFinancialDashboard() {
            const canvasPerf = document.getElementById('chart-performance');
            const canvasDep = document.getElementById('chart-depenses');
            if(!canvasPerf || !canvasDep) return;

            if(perfChart) perfChart.destroy();
            if(expChart) expChart.destroy();

            let totalCA = 0, totalCarb = 0, totalRoute = 0, totalCoulage = 0;
            const voyages = appData["BD_Voyages"] || [];

            for(let i=1; i<voyages.length; i++) {
                if (isDateInSelectedRange(voyages[i][1])) {
                    totalCA += (parseFloat(voyages[i][6] || 0) * parseFloat(voyages[i][10] || 0)) || 100000;
                    totalCarb += parseFloat(voyages[i][12] || 0);
                    totalRoute += parseFloat(voyages[i][13] || 0);
                    totalCoulage += parseFloat(voyages[i][11] || 0);
                }
            }

            const ctxP = canvasPerf.getContext('2d');
            perfChart = new Chart(ctxP, {
                type: 'bar',
                data: {
                    labels: ["Chiffre d'Affaires", "Charges", "Marge Nette"],
                    datasets: [{
                        data: [totalCA, (totalCarb + totalRoute + totalCoulage), (totalCA - (totalCarb + totalRoute + totalCoulage))],
                        backgroundColor: ['#4f46e5', '#f43f5e', '#10b981'], borderRadius: 6
                    }]
                },
                options: { responsive: true, maintainAspectRatio: false }
            });

            const ctxE = canvasDep.getContext('2d');
            expChart = new Chart(ctxE, {
                type: 'pie',
                data: {
                    labels: ["Carburant", "Frais de Route", "Pertes Coulage"],
                    datasets: [{ data: [totalCarb, totalRoute, totalCoulage], backgroundColor: ['#3b82f6', '#f59e0b', '#ef4444'] }]
                },
                options: { responsive: true, maintainAspectRatio: false }
            });
        }

        function renderExcelTable(matrix, filterText = "") {
            const table = document.getElementById('data-table'); table.innerHTML = "";
            if(!matrix || matrix.length === 0) return;

            const searchLower = filterText.toLowerCase();
            const dateColIdx = matrix[0].findIndex(h => h.toLowerCase() === "date" || h.toLowerCase() === "horodatage");
            const maxCols = Math.max(...matrix.map(r => r.length));

            matrix.forEach((row, rowIndex) => {
                if(rowIndex > 0 && filterText && !row.join(" ").toLowerCase().includes(searchLower)) return;
                if(rowIndex > 0 && dateColIdx !== -1 && !isDateInSelectedRange(row[dateColIdx])) return;

                const tr = document.createElement('tr');
                tr.className = rowIndex === 0 ? "bg-slate-100 border-b border-slate-200 font-bold text-slate-700 sticky top-0 shadow-xs" : "border-b border-slate-100 hover:bg-slate-50/70";

                for(let c = 0; c < maxCols; c++) {
                    const cell = rowIndex === 0 ? document.createElement('th') : document.createElement('td');
                    cell.className = "px-4 py-2.5 whitespace-nowrap overflow-hidden text-ellipsis max-w-xs border-r border-slate-100 text-xs";
                    let cellVal = row[c] !== undefined ? row[c] : "";
                    
                    if(rowIndex !== 0 && (matrix[0][c].includes("Date") || matrix[0][c] === "Horodatage")) {
                        cell.innerText = cellVal;
                    } 
                    else if(rowIndex !== 0 && !isNaN(cellVal) && cellVal !== "" && cellVal.length > 3 && !matrix[0][c].includes("Téléphone") && !matrix[0][c].includes("N°") && !matrix[0][c].includes("Mot de Passe") && !matrix[0][c].includes("Droits")) {
                        cell.className += " text-right font-mono text-slate-900 font-medium";
                        cell.innerText = parseFloat(cellVal).toLocaleString('fr-FR');
                    } else {
                        cell.innerText = cellVal;
                    }
                    tr.appendChild(cell);
                }

                const actionCell = rowIndex === 0 ? document.createElement('th') : document.createElement('td');
                actionCell.className = "px-4 py-2.5 text-center text-slate-500 bg-slate-50 font-bold text-xs";
                if (rowIndex === 0) {
                    actionCell.innerText = "Actions";
                } else if (aAccesAuModule(activeModule) && activeModule !== "Historique_Mouvements") {
                    actionCell.innerHTML = `
                        <button onclick="ouvrirFormulaireModification(${rowIndex})" class="text-indigo-600 hover:text-indigo-900 mr-2"><i class="fa-solid fa-pen-to-square"></i></button>
                        <button onclick="supprimerLigne(${rowIndex})" class="text-red-500 hover:text-red-700"><i class="fa-solid fa-trash-can"></i></button>
                    `;
                } else {
                    actionCell.innerText = "-";
                }
                tr.appendChild(actionCell); table.appendChild(tr);
            });
        }

        document.getElementById('db-search').addEventListener('input', (e) => {
            renderExcelTable(appData[activeModule], e.target.value);
        });

        function loadTruckPreviewReport() {
            const truckName = document.getElementById('preview-truck-selector').value;
            if(!truckName) return;

            const camions = appData["BD_Camions"];
            const metaBox = document.getElementById('truck-meta-box'); metaBox.innerHTML = "";
            let dataCamion = camions.find(c => c[1] === truckName);
            
            const voyages = appData["BD_Voyages"] || [];
            let totalVoyagesDuCamion = 0;
            for(let v = 1; v < voyages.length; v++) {
                if(voyages[v][2] === truckName) totalVoyagesDuCamion++;
            }

            if(dataCamion) {
                camions[0].forEach((label, idx) => {
                    metaBox.innerHTML += `<div class="flex justify-between py-1.5 border-b border-slate-100"><span class="text-slate-400">${label}</span><span class="font-semibold text-slate-800">${dataCamion[idx]}</span></div>`;
                });
                metaBox.innerHTML += `<div class="flex justify-between py-1.5 border-b border-slate-100 bg-indigo-50/50 px-1 rounded"><span class="text-indigo-600 font-bold">Nombre total de voyages</span><span class="font-black text-indigo-700 font-mono">${totalVoyagesDuCamion}</span></div>`;
            }

            const tableVoyages = document.getElementById('table-preview-voyages');
            tableVoyages.innerHTML = `<tr class="bg-slate-100 border-b border-slate-200 font-bold text-slate-700"><th class="p-2">ID Voyage</th><th class="p-2">Date</th><th class="p-2">Destination</th><th class="p-2 text-right">CA Réel (XOF)</th><th class="p-2 text-right">Charges Route</th><th class="p-2 text-right">Coulage</th><th class="p-2 text-center">Statut</th></tr>`;

            let caIndividuelTotal = 0; let chargesVoyagesTotal = 0; let coulageIndividuelTotal = 0; let depensesDirectesTotal = 0;

            for(let i=1; i<voyages.length; i++) {
                if(voyages[i][2] === truckName) {
                    let caBrut = parseFloat(voyages[i][6] || 0) * parseFloat(voyages[i][10] || 0);
                    let carb = parseFloat(voyages[i][12] || 0);
                    let route = parseFloat(voyages[i][13] || 0);
                    let coulage = parseFloat(voyages[i][11] || 0);
                    
                    caIndividuelTotal += caBrut;
                    chargesVoyagesTotal += (carb + route);
                    coulageIndividuelTotal += coulage;

                    let badgeColor = voyages[i][14] === "Terminé" ? "bg-emerald-100 text-emerald-800" : "bg-amber-100 text-amber-800";
                    
                    tableVoyages.innerHTML += `
                        <tr class="border-b border-slate-100">
                            <td class="p-2 font-medium">${voyages[i][0]}</td>
                            <td class="p-2">${voyages[i][1]}</td>
                            <td class="p-2">${voyages[i][4]}</td>
                            <td class="p-2 text-right font-mono font-semibold">${Math.round(caBrut).toLocaleString('fr-FR')}</td>
                            <td class="p-2 text-right font-mono text-slate-500">${Math.round(carb + route).toLocaleString('fr-FR')}</td>
                            <td class="p-2 text-right font-mono text-rose-600">-${Math.round(coulage).toLocaleString('fr-FR')}</td>
                            <td class="p-2 text-center"><span class="px-2 py-0.5 rounded text-[10px] font-black uppercase ${badgeColor}">${voyages[i][14]}</span></td>
                        </tr>`;
                }
            }

            const depenses = appData["BD_Dépenses"] || [];
            depenses.forEach((dep, dIdx) => {
                if(dIdx > 0 && dep[2] === truckName && dep[3] !== "Carburant") depensesDirectesTotal += parseFloat(dep[4] || 0);
            });

            const maintenances = appData["BD_Maintenance"] || [];
            maintenances.forEach((mnt, mIdx) => {
                if(mIdx > 0 && mnt[2] === truckName) depensesDirectesTotal += parseFloat(mnt[5] || 0);
            });

            const financialBox = document.getElementById('truck-financial-box');
            let totalChargesCamion = chargesVoyagesTotal + coulageIndividuelTotal + depensesDirectesTotal;
            let margeNetteCamion = caIndividuelTotal - totalChargesCamion;
            let efficatiteCamion = caIndividuelTotal > 0 ? Math.round((margeNetteCamion / caIndividuelTotal) * 100) : 0;

            financialBox.innerHTML = `
                <div class="space-y-1.5 bg-slate-50 p-2.5 rounded-xl border border-slate-200">
                    <div class="flex justify-between"><span class="text-slate-500">CA Brut Cumulé :</span><span class="font-bold font-mono text-slate-900">${Math.round(caIndividuelTotal).toLocaleString('fr-FR')} XOF</span></div>
                    <div class="flex justify-between text-rose-600"><span class="text-slate-500">Charges de Route :</span><span class="font-mono font-semibold">-${Math.round(chargesVoyagesTotal).toLocaleString('fr-FR')} XOF</span></div>
                    <div class="flex justify-between text-rose-600"><span class="text-slate-500">Pertes Coulage :</span><span class="font-mono font-semibold">-${Math.round(coulageIndividuelTotal).toLocaleString('fr-FR')} XOF</span></div>
                    <div class="flex justify-between text-rose-700"><span class="text-slate-500">Maint. & Ateliers :</span><span class="font-mono font-semibold">-${Math.round(depensesDirectesTotal).toLocaleString('fr-FR')} XOF</span></div>
                    <div class="h-px bg-slate-200 my-1"></div>
                    <div class="flex justify-between items-center p-1.5 rounded bg-white font-black ${margeNetteCamion >= 0 ? 'text-emerald-600' : 'text-red-600'}">
                        <span>Marge Nette :</span><span class="font-mono">${Math.round(margeNetteCamion).toLocaleString('fr-FR')} XOF</span>
                    </div>
                    <div class="flex justify-between text-[10px] pt-1 text-slate-400 font-bold uppercase"><span>Rendement Véhicule :</span><span class="text-indigo-600">${efficatiteCamion} %</span></div>
                </div>
            `;
        }

        function loadDriverPreviewReport() {
            const driverName = document.getElementById('preview-driver-selector').value;
            if(!driverName) return;

            const chauffeurs = appData["BD_Chauffeurs"];
            let fChauffeur = chauffeurs.find(d => d[2] === driverName);
            if(!fChauffeur) return;

            let salaireDeBase = parseFloat(fChauffeur[5] || 200000);
            let totalCoulageDeduire = 0; let voyagesAssociesCount = 0;

            const tableDriverVoyages = document.getElementById('table-driver-voyages');
            tableDriverVoyages.innerHTML = `<tr class="bg-slate-100 border-b border-slate-200 font-bold text-slate-700"><th class="p-2">ID Voyage</th><th class="p-2">Destination</th><th class="p-2">Bon / Quantité</th><th class="p-2 text-right">Coulage Constaté</th><th class="p-2 text-center">Action</th></tr>`;

            const voyages = appData["BD_Voyages"] || [];
            for(let i=1; i<voyages.length; i++) {
                if(voyages[i][3] === driverName) {
                    voyagesAssociesCount++;
                    let coulageVal = parseFloat(voyages[i][11] || 0);
                    totalCoulageDeduire += coulageVal;
                    
                    let actionColMarkup = "-";
                    if (aAccesAuModule("BD_Voyages")) {
                        actionColMarkup = voyages[i][14] === 'En cours' ? `<button onclick="cloturerVoyageDirect(${i})" class="bg-emerald-600 hover:bg-emerald-700 text-white font-bold text-[10px] px-2 py-1 rounded shadow-xs transition">Clôturer Voyage</button>` : `<span class="text-xs text-emerald-600 font-bold"><i class="fa-solid fa-check-double"></i> Terminé</span>`;
                    }

                    tableDriverVoyages.innerHTML += `
                        <tr class="border-b border-slate-100">
                            <td class="p-2 font-medium text-indigo-600">${voyages[i][0]}</td>
                            <td class="p-2 font-medium">${voyages[i][4]}</td>
                            <td class="p-2">N°${voyages[i][5]} &bull; ${voyages[i][6]}L</td>
                            <td class="p-2 text-right text-rose-600 font-mono font-bold">-${coulageVal.toLocaleString('fr-FR')} XOF</td>
                            <td class="p-2 text-center">${actionColMarkup}</td>
                        </tr>`;
                }
            }

            const payrollBox = document.getElementById('driver-payroll-box');
            let netA_Payer = salaireDeBase - totalCoulageDeduire;
            
            payrollBox.innerHTML = `
                <div class="space-y-2">
                    <div class="flex justify-between py-1.5 border-b border-slate-100"><span class="text-slate-400">Chauffeur</span><span class="font-bold text-slate-800 uppercase">${fChauffeur[1]} ${fChauffeur[2]}</span></div>
                    <div class="flex justify-between py-1.5 border-b border-slate-100"><span class="text-slate-400">Téléphone</span><span class="font-semibold">${fChauffeur[3]}</span></div>
                    <div class="flex justify-between py-1.5 border-b border-slate-100"><span class="text-slate-400">Total Voyages</span><span class="font-bold text-slate-900 bg-slate-100 px-2 py-0.5 rounded">${voyagesAssociesCount}</span></div>
                    <div class="flex justify-between py-1.5 border-b border-slate-100"><span class="text-slate-500 font-semibold">Salaire Fixe Mensuel</span><span class="font-mono font-bold">${salaireDeBase.toLocaleString('fr-FR')} XOF</span></div>
                    <div class="flex justify-between py-1.5 border-b border-slate-100 text-rose-600 font-medium"><span class="text-slate-400">Déductions (Coulage Flotte)</span><span class="font-mono font-bold">-${totalCoulageDeduire.toLocaleString('fr-FR')} XOF</span></div>
                    <div class="flex justify-between p-2.5 rounded-xl text-xs font-black bg-emerald-50 text-emerald-700 mt-4 shadow-3xs">
                        <span>Net à Payer calculé :</span><span class="font-mono text-sm">${Math.round(netA_Payer).toLocaleString('fr-FR')} XOF</span>
                    </div>
                </div>`;
        }

        function cloturerVoyageDirect(rowIndex) {
            if (!aAccesAuModule("BD_Voyages")) return;
            if(confirm("Confirmez-vous l'arrivée définitive du camion et la clôture de ce voyage ?")) {
                appData["BD_Voyages"][rowIndex][14] = "Terminé";
                persisterDonneesEtSauvegarderAutomatiquement();
                ajouterLogMouvement(currentConnectedUser, "Clôture Mission", "BD_Voyages", `Voyage ${appData["BD_Voyages"][rowIndex][0]} passé au statut Terminé.`);
                loadDriverPreviewReport();
                calculateFinancialKPIs();
            }
        }

        function genererChampsFormulaire(valuesMap = null) {
            const form = document.getElementById('dynamic-form'); form.innerHTML = "";
            if(!appData[activeModule]) return;
            
            appData[activeModule][0].forEach((h, idx) => {
                const div = document.createElement('div'); div.className = "flex flex-col space-y-1";
                let currentVal = valuesMap ? valuesMap[idx] : "";

                let isReadOnly = (h === "Chiffre d'Affaires Brut Prévisionnel" || h === "Quantité après Freinte" || h === "Montant à Déduire (Coulage)");
                let labelHTML = `<label class="text-[10px] font-bold text-slate-500 uppercase tracking-wide">${h} ${isReadOnly ? ' 🖥️ (Calculé)' : ''}</label>`;
                
                if(h === "Statut du Voyage") {
                    div.innerHTML = labelHTML + `
                        <select required name="field_${idx}" class="w-full border border-slate-200 rounded-lg px-3 py-1.5 text-xs bg-white focus:border-indigo-500">
                            <option value="En cours" ${currentVal === 'En cours' ? 'selected' : ''}>En cours</option>
                            <option value="Terminé" ${currentVal === 'Terminé' ? 'selected' : ''}>Terminé</option>
                        </select>`;
                }
                else if(h === "Droits d'accès" && activeModule === 'Gestion_Utilisateurs') {
                    let rightsHTML = labelHTML + `<div class="p-3 bg-slate-50 rounded-xl border border-slate-200 space-y-2">`;
                    rightsHTML += `
                        <label class="flex items-center space-x-2 text-xs font-semibold text-indigo-600 cursor-pointer">
                            <input type="checkbox" id="chk-all-rights" ${currentVal === 'all' ? 'checked' : ''} onchange="toggleAllRights(this)" class="rounded text-indigo-600 focus:ring-indigo-500">
                            <span>Accès Administrateur Total (all)</span>
                        </label>
                        <div class="h-px bg-slate-200 my-2"></div>
                        <p class="text-[10px] font-bold text-slate-400 uppercase tracking-wider">Autorisations modulaires ciblées :</p>
                        <div class="grid grid-cols-2 gap-2 pt-1">
                    `;
                    
                    const listModules = ['dashboard', 'preview', 'chauffeur_preview', 'BD_Camions', 'BD_Voyages', 'BD_Dépenses', 'BD_Maintenance', 'BD_Chauffeurs', 'Gestion_Utilisateurs', 'configuration_systeme'];
                    
                    let activeRightsArr = currentVal ? currentVal.split(',').map(s => s.trim()) : [];
                    
                    listModules.forEach(mod => {
                        let isChecked = (currentVal === 'all' || activeRightsArr.includes(mod)) ? 'checked' : '';
                        let isDisabled = currentVal === 'all' ? 'disabled' : '';
                        let cleanLabel = mod === 'preview' ? 'Analytique Camion' : (mod === 'chauffeur_preview' ? 'Fiche Chauffeur' : (mod === 'configuration_systeme' ? 'Personnalisation' : mod.replace('BD_', 'Registre ')));
                        rightsHTML += `
                            <label class="flex items-center space-x-2 text-xs cursor-pointer text-slate-600 hover:text-slate-900">
                                <input type="checkbox" value="${mod}" ${isChecked} ${isDisabled} onchange="updateRightsHiddenInput()" class="mod-checkbox rounded text-indigo-600 focus:ring-indigo-500">
                                <span>${cleanLabel}</span>
                            </label>
                        `;
                    });
                    rightsHTML += `</div></div><input type="hidden" name="field_${idx}" id="final-rights-input" value="${currentVal}">`;
                    div.innerHTML = rightsHTML;
                }
                else if(h === "Type de dépense" && activeModule === 'BD_Dépenses') {
                    let selectDep = labelHTML + `<select required name="field_${idx}" class="w-full border border-slate-200 rounded-lg px-3 py-1.5 text-xs bg-white focus:border-indigo-500">`;
                    LISTE_DEPENSES.forEach(dep => {
                        selectDep += `<option value="${dep}" ${dep === currentVal ? "selected" : ""}>${dep}</option>`;
                    });
                    selectDep += `</select>`; div.innerHTML = selectDep;
                }
                else if(h === "Type de maintenance" && activeModule === 'BD_Maintenance') {
                    let selectMnt = labelHTML + `<select required name="field_${idx}" id="maintenance-type-field" class="w-full border border-slate-200 rounded-lg px-3 py-1.5 text-xs bg-white focus:border-indigo-500">`;
                    LISTE_MAINTENANCES.forEach(mnt => {
                        selectMnt += `<option value="${mnt}" ${mnt === currentVal ? "selected" : ""}>${mnt}</option>`;
                    });
                    selectMnt += `</select>`; div.innerHTML = selectMnt;
                }
                else if(h === "Missions / Tâches" && activeModule === 'Gestion_Utilisateurs') {
                    div.innerHTML = labelHTML + `<textarea required name="field_${idx}" rows="2" class="w-full border border-slate-200 rounded-lg px-3 py-1.5 text-xs focus:border-indigo-500" placeholder="Lister ici les missions de l'agent...">${currentVal}</textarea>`;
                }
                else if(h === "Camion" && activeModule !== 'BD_Camions') {
                    let selectCamion = labelHTML + `<select required name="field_${idx}" id="camion-selector-field" class="w-full border border-slate-200 rounded-lg px-3 py-1.5 text-xs bg-white focus:border-indigo-500">`;
                    for(let i=1; i<appData["BD_Camions"].length; i++){
                        let codeCamion = appData["BD_Camions"][i][1];
                        selectCamion += `<option value="${codeCamion}" ${codeCamion === currentVal ? "selected" : ""}>${codeCamion}</option>`;
                    }
                    selectCamion += `</select>`; div.innerHTML = selectCamion;
                }
                else if(h === "Chauffeur" && activeModule === 'BD_Voyages') {
                    let selectChauffeur = labelHTML + `<select required name="field_${idx}" class="w-full border border-slate-200 rounded-lg px-3 py-1.5 text-xs bg-white focus:border-indigo-500">`;
                    for(let i=1; i<appData["BD_Chauffeurs"].length; i++){
                        let nomChauffeur = appData["BD_Chauffeurs"][i][2];
                        selectChauffeur += `<option value="${nomChauffeur}" ${nomChauffeur === currentVal ? "selected" : ""}>${appData["BD_Chauffeurs"][i][1]} ${nomChauffeur}</option>`;
                    }
                    selectChauffeur += `</select>`; div.innerHTML = selectChauffeur;
                }
                else {
                    let typeInput = h.includes('Montant') || h.includes('Coût') || h.includes('Prix') || h.includes('Capacité') || h.includes('Quantité') || h.includes('Taux') || h.includes('Seuil') ? "number" : (h.includes('Date') ? "date" : "text");
                    div.innerHTML = labelHTML + `<input type="${typeInput}" step="any" ${isReadOnly ? 'readonly class="w-full border border-slate-200 rounded-lg px-3 py-1.5 text-xs bg-slate-100 font-bold font-mono"' : 'class="w-full border border-slate-200 rounded-lg px-3 py-1.5 text-xs focus:border-indigo-500"'} name="field_${idx}" id="form-field-${idx}" value="${currentVal}" required>`;
                }
                form.appendChild(div);
            });

            if(activeModule === "BD_Camions") {
                const inputCapacite = form.querySelector('input[name="field_6"]');
                const inputPrix = form.querySelector('input[name="field_7"]');
                const inputCA = form.querySelector('input[name="field_8"]');

                if(inputCapacite && inputPrix && inputCA) {
                    const calculerCABrutCamion = () => {
                        let cap = parseFloat(inputCapacite.value) || 0;
                        let px = parseFloat(inputPrix.value) || 0;
                        inputCA.value = Math.round(cap * px);
                    };
                    inputCapacite.addEventListener('input', calculerCABrutCamion);
                    inputPrix.addEventListener('input', calculerCABrutCamion);
                }
            }

            if(activeModule === "BD_Voyages") {
                const inputQteDep = form.querySelector('input[name="field_6"]');
                const inputTauxFreinte = form.querySelector('input[name="field_8"]');
                const inputQteApresFreinte = form.querySelector('input[name="field_9"]');
                const inputPrixProd = form.querySelector('input[name="field_10"]');
                const inputMontantDeduire = form.querySelector('input[name="field_11"]');

                if(inputQteDep && inputTauxFreinte && inputQteApresFreinte && inputPrixProd && inputMontantDeduire) {
                    const effectuerCalculsAutomatiquesVoyage = () => {
                        let qteD = parseFloat(inputQteDep.value) || 0;
                        let tauxF = parseFloat(inputTauxFreinte.value) || 0;
                        let pxP = parseFloat(inputPrixProd.value) || 0;

                        let qteApres = qteD * (1 - (tauxF / 100));
                        inputQteApresFreinte.value = qteApres.toFixed(2);

                        let perteVolume = qteD - qteApres;
                        inputMontantDeduire.value = Math.round(perteVolume * pxP);
                    };
                    inputQteDep.addEventListener('input', effectuerCalculsAutomatiquesVoyage);
                    inputTauxFreinte.addEventListener('input', effectuerCalculsAutomatiquesVoyage);
                    inputPrixProd.addEventListener('input', effectuerCalculsAutomatiquesVoyage);
                }
            }
        }

        function toggleAllRights(masterSrc) {
            const checkboxes = document.querySelectorAll('.mod-checkbox');
            checkboxes.forEach(cb => {
                if (!masterSrc.checked) {
                    cb.checked = false; 
                } else {
                    cb.checked = true;
                }
                cb.disabled = masterSrc.checked; 
            });
            updateRightsHiddenInput();
        }

        function updateRightsHiddenInput() {
            const chkAll = document.getElementById('chk-all-rights');
            const inputFinal = document.getElementById('final-rights-input');
            if(!inputFinal) return;
            
            if(chkAll && chkAll.checked) {
                inputFinal.value = "all";
            } else {
                const checkedMods = [];
                document.querySelectorAll('.mod-checkbox:checked').forEach(cb => {
                    checkedMods.push(cb.value);
                });
                inputFinal.value = checkedMods.length > 0 ? checkedMods.join(", ") : "dashboard";
            }
        }

        function ouvrirFormulaireAjout() {
            if (!aAccesAuModule(activeModule)) return;
            document.getElementById('edit-row-index').value = "";
            document.getElementById('modal-error-msg').classList.add('hidden');
            document.getElementById('modal-form-title').innerHTML = `<i class="fa-solid fa-file-signature text-indigo-500 mr-2"></i> Nouvel Enregistrement - Réseau Local`;
            genererChampsFormulaire();
            document.getElementById('form-modal').classList.remove('hidden');
        }

        function ouvrirFormulaireModification(rowIndex) {
            if (!aAccesAuModule(activeModule)) return;
            document.getElementById('edit-row-index').value = rowIndex;
            document.getElementById('modal-error-msg').classList.add('hidden');
            document.getElementById('modal-form-title').innerHTML = `<i class="fa-solid fa-pen-to-square text-indigo-500 mr-2"></i> Modifier l'Enregistrement`;
            genererChampsFormulaire(appData[activeModule][rowIndex]);
            
            const chkAll = document.getElementById('chk-all-rights');
            if(chkAll && chkAll.checked) {
                document.querySelectorAll('.mod-checkbox').forEach(cb => cb.disabled = true);
            }
            
            document.getElementById('form-modal').classList.remove('hidden');
        }

        function fermerFormulaire() { document.getElementById('form-modal').classList.add('hidden'); }

        function enregistrerDonnee(event) {
            event.preventDefault();
            if (!aAccesAuModule(activeModule)) return;

            if(activeModule === "Gestion_Utilisateurs") {
                updateRightsHiddenInput();
            }

            const formData = new FormData(event.target);
            const targetRow = [];
            const headerLength = appData[activeModule][0].length;
            
            for(let i = 0; i < headerLength; i++) {
                targetRow.push(formData.get(`field_${i}`));
            }

            const editIndex = document.getElementById('edit-row-index').value;
            const errorZone = document.getElementById('modal-error-msg');
            const errorText = document.getElementById('modal-error-text');

            if (activeModule === "BD_Voyages") {
                const camionSaisi = targetRow[2]; 
                const statusSaisi = targetRow[14]; 
                const voyages = appData["BD_Voyages"];
                
                if (statusSaisi === "En cours") {
                    for(let i=1; i<voyages.length; i++) {
                        if(i === parseInt(editIndex)) continue;
                        if(voyages[i][2] === camionSaisi && voyages[i][14] === "En cours") {
                            errorText.innerText = `🚨 SÉCURITÉ : Le véhicule ${camionSaisi} possède déjà une mission active au statut "En cours". Saisie rejetée !`;
                            errorZone.classList.remove('hidden');
                            return;
                        }
                    }
                }
            }

            if (activeModule === "BD_Maintenance") {
                const typeMnt = targetRow[3]; 
                const camionSaisi = targetRow[2]; 

                if (typeMnt === "Vidange Moteur") {
                    const voyages = appData["BD_Voyages"] || [];
                    let totalVoyagesHistorique = 0;
                    
                    for(let v = 1; v < voyages.length; v++) {
                        if(voyages[v][2] === camionSaisi) {
                            totalVoyagesHistorique++;
                        }
                    }

                    if (totalVoyagesHistorique <= 0 || totalVoyagesHistorique % 2 !== 0) {
                        errorText.innerText = `🚨 VALIDATION INTERDITE : Impossible d'enregistrer la vidange pour ${camionSaisi}. Le nombre total de voyages associés (${totalVoyagesHistorique}) n'est pas un multiple de 2 pair supérieur à zéro.`;
                        errorZone.classList.remove('hidden');
                        return;
                    }
                }
            }

            if (editIndex !== "") {
                appData[activeModule][editIndex] = targetRow;
                ajouterLogMouvement(currentConnectedUser, "Modification", activeModule, `Ligne ${editIndex} mise à jour.`);
            } else {
                appData[activeModule].push(targetRow);
                ajouterLogMouvement(currentConnectedUser, "Création", activeModule, `Nouvel élément inséré.`);
            }

            persisterDonneesEtSauvegarderAutomatiquement();
            fermerFormulaire();
            selectView(activeModule);
            populateTruckAndDriverSelectors();
        }

        function supprimerLigne(rowIndex) {
            if (!aAccesAuModule(activeModule)) return;
            if(confirm("Confirmez-vous la suppression définitive de cette entrée sur le réseau distant ?")) {
                ajouterLogMouvement(currentConnectedUser, "Suppression", activeModule, `Suppression de l'entrée : ${appData[activeModule][rowIndex][0]}`);
                appData[activeModule].splice(rowIndex, 1);
                persisterDonneesEtSauvegarderAutomatiquement();
                selectView(activeModule);
                populateTruckAndDriverSelectors();
            }
        }
    </script>
</body>
</html>
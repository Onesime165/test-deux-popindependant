import streamlit as st
import pandas as pd
import numpy as np
from scipy import stats
import plotly.express as px
from statsmodels.stats.proportion import proportions_ztest
import openpyxl
from streamlit_option_menu import option_menu

# --- Custom CSS for Dark Technological Theme ---
st.markdown("""
    <style>
    @import url('https://fonts.googleapis.com/css2?family=Orbitron:wght@400;700;900&family=Roboto:wght@300;400;500&display=swap');

    html, body, [class*="css"] {
        font-family: 'Roboto', sans-serif;
        background: linear-gradient(135deg, #0c0c0c 0%, #1a1a2e 50%, #16213e 100%);
        color: #e0e6ed;
    }

    .stApp {
        background: linear-gradient(135deg, #0c0c0c 0%, #1a1a2e 50%, #16213e 100%);
    }

    .sidebar .sidebar-content {
        background: linear-gradient(180deg, #0f0f23 0%, #1a1a2e 100%);
        border-right: 2px solid #00ffff;
        box-shadow: 5px 0 15px rgba(0, 255, 255, 0.1);
    }

    .stButton>button {
        background: linear-gradient(45deg, #00ffff, #00ff88);
        border: none;
        color: #0f0f23;
        font-weight: bold;
        border-radius: 25px;
        text-transform: uppercase;
        transition: all 0.3s ease;
    }

    .stButton>button:hover {
        transform: translateY(-2px);
        box-shadow: 0 5px 15px rgba(0, 255, 255, 0.4);
    }

    h1, h2, h3, h4 {
        color: #00ffff;
        font-family: 'Orbitron', monospace;
        text-shadow: 0 0 8px rgba(0, 255, 255, 0.5);
    }

    .stTextInput>div>input, .stSelectbox>div>select {
        background: rgba(15, 15, 35, 0.9);
        border: 1px solid #00ffff;
        color: #e0e6ed;
        border-radius: 5px;
    }

    .stDataFrame table {
        background: rgba(15, 15, 35, 0.6);
        color: #e0e6ed;
        border: 1px solid rgba(0, 255, 255, 0.2);
    }

    .stDataFrame thead th {
        background: linear-gradient(90deg, #0f3460 0%, #16537e 100%);
        color: #00ffff;
        border-bottom: 2px solid #00ffff;
    }

    pre {
        background: rgba(0, 0, 0, 0.8);
        color: #00ff88;
        border: 1px solid #00ffff;
        border-radius: 8px;
        padding: 15px;
        font-family: 'Courier New', monospace;
    }

    .author-info {
        background: linear-gradient(135deg, rgba(15, 15, 35, 0.9) 0%, rgba(26, 26, 46, 0.9) 100%);
        border: 1px solid #00ffff;
        border-radius: 10px;
        padding: 15px;
        margin: 15px;
        box-shadow: 0 5px 20px rgba(0, 255, 255, 0.15);
        color: #b0c4de;
        font-size: 13px;
        text-align: center;
    }

    .author-info h4 {
        text-align: center;
        margin-bottom: 12px;
        font-size: 16px;
    }

    .author-info a {
        color: #00ff88 !important;
        text-decoration: none;
    }

    .author-info a:hover {
        color: #00ffff !important;
        text-shadow: 0 0 5px rgba(0, 255, 255, 0.7);
    }

    hr {
        border: none;
        height: 1px;
        background: linear-gradient(90deg, transparent, #00ffff, transparent);
    }

    .result-box {
        background: linear-gradient(135deg, rgba(15, 15, 35, 0.9) 0%, rgba(26, 26, 46, 0.9) 100%);
        border: 2px solid #00ffff;
        border-radius: 10px;
        padding: 20px;
        margin: 15px 0;
        box-shadow: 0 5px 20px rgba(0, 255, 255, 0.15);
        font-family: 'Roboto', sans-serif;
        color: #e0e6ed;
    }

    .result-box h4 {
        color: #00ffff;
        font-family: 'Orbitron', monospace;
        text-shadow: 0 0 8px rgba(0, 255, 255, 0.5);
        margin-bottom: 10px;
    }

    .result-box p {
        margin: 5px 0;
        font-size: 14px;
    }

    .styled-table {
        background: linear-gradient(135deg, rgba(15, 15, 35, 0.9) 0%, rgba(26, 26, 46, 0.9) 100%);
        border: 2px solid #00ffff;
        border-radius: 8px;
        padding: 10px;
        box-shadow: 0 5px 15px rgba(0, 255, 255, 0.15);
        color: #e0e6ed;
        width: 100%;
        border-collapse: collapse;
    }

    .styled-table th, .styled-table td {
        padding: 10px;
        border: 1px solid rgba(0, 255, 255, 0.2);
        text-align: left;
    }

    .styled-table th {
        background: linear-gradient(90deg, #0f3460 0%, #16537e 100%);
        color: #00ffff;
        font-family: 'Orbitron', monospace;
    }

    .styled-table tr:hover {
        background: rgba(0, 255, 255, 0.1);
    }
    </style>
""", unsafe_allow_html=True)

# --- Sidebar Navigation ---
with st.sidebar:
    selected = option_menu(
        menu_title="Tests d'Égalité",
        options=["Importation des données", "Test des moyennes", "Test des proportions", "Résultats combinés"],
        icons=["upload", "balance-scale", "chart-pie", "table"],
        menu_icon="cast",
        default_index=0,
        styles={
            "container": {"background": "linear-gradient(180deg, #0f0f23 0%, #1a1a2e 100%)", "border-right": "2px solid #00ffff"},
            "icon": {"color": "#b0c4de", "font-size": "20px"},
            "nav-link": {"color": "#b0c4de", "font-family": "'Roboto', sans-serif", "border-left": "3px solid transparent"},
            "nav-link-selected": {"color": "#00ffff", "background": "rgba(0, 255, 255, 0.1)", "border-left": "3px solid #00ffff"}
        }
    )
    
    st.markdown("<hr>", unsafe_allow_html=True)
    st.markdown("""
        <div class="author-info">
            <h4>À propos de l'auteur</h4>
            <p>Nom : N'dri</p>
            <p>Prénom : Abo Onesime</p>
            <p>Poste : Statisticien-Data Scientist</p>
            <p>Tél : 07-68-05-98-87 / 01-01-75-11-81</p>
            <p>Email : <a href="mailto:ndriablatie123@gmail.com">ndriablatie123@gmail.com</a></p>
            <p>LinkedIn : <a href="https://www.linkedin.com/in/abo-onesime-n-dri-54a537200/" target="_blank">Profil LinkedIn</a></p>
            <p>GitHub : <a href="https://github.com/Aboonesime" target="_blank">Mon GitHub</a></p>
        </div>
    """, unsafe_allow_html=True)

# --- Initialize Session State ---
if "data" not in st.session_state:
    st.session_state.data = None
if "normality_group1" not in st.session_state:
    st.session_state.normality_group1 = None
if "normality_group2" not in st.session_state:
    st.session_state.normality_group2 = None
if "variance_equal" not in st.session_state:
    st.session_state.variance_equal = None
if "prop_test_result" not in st.session_state:
    st.session_state.prop_test_result = None

# --- Helper Functions ---
def validate_means_data(df, quant_var, qual_var):
    if quant_var not in df.columns or qual_var not in df.columns:
        return "Erreur : Variables non trouvées dans les données."
    qual_levels = df[qual_var].dropna().nunique()
    if qual_levels != 2:
        return "Erreur : La variable qualitative doit avoir exactement 2 modalités."
    if df[quant_var].isna().any() or df[qual_var].isna().any():
        return "Erreur : Les variables sélectionnées contiennent des valeurs manquantes."
    return None

def validate_props_data(df, var1, var2):
    if var1 not in df.columns or var2 not in df.columns:
        return "Erreur : Variables non trouvées dans les données."
    if var1 == var2:
        return "Erreur : Veuillez sélectionner deux variables différentes."
    if df[var1].isna().any() or df[var2].isna().any():
        return "Erreur : Les variables sélectionnées contiennent des valeurs manquantes."
    if df[var1].nunique() != 2 or df[var2].nunique() != 2:
        return "Erreur : Les variables qualitatives doivent avoir exactement 2 modalités."
    return None

def f_test(x, y):
    var_x, var_y = np.var(x, ddof=1), np.var(y, ddof=1)
    if var_x >= var_y:
        f_stat = var_x / var_y
        df1, df2 = len(x) - 1, len(y) - 1
    else:
        f_stat = var_y / var_x
        df1, df2 = len(y) - 1, len(x) - 1
    p_value = 2 * (1 - stats.f.cdf(f_stat, df1, df2))
    return f_stat, p_value

# --- Page: Importation des données ---
if selected == "Importation des données":
    st.header("Importation des données")
    
    uploaded_file = st.file_uploader("Choisir un fichier CSV ou Excel", type=["csv", "xlsx", "xls"])
    header = st.checkbox("En-têtes", value=True)
    separator = st.selectbox("Séparateur (CSV)", options=[",", ";", "\t"], index=0)
    quote = st.selectbox("Guillemets (CSV)", options=['', '"', "'"], index=1)
    
    if uploaded_file:
        try:
            if uploaded_file.name.endswith(".csv"):
                df = pd.read_csv(uploaded_file, header=0 if header else None, sep=separator, quotechar=quote)
            else:
                df = pd.read_excel(uploaded_file, header=0 if header else None)
            
            # Convert character columns to categorical
            for col in df.select_dtypes(include=['object']).columns:
                df[col] = df[col].astype('category')
            
            # Limit to 1M rows
            if len(df) > 1000000:
                df = df.iloc[:1000000]
                st.warning("Les données ont été limitées à 1 million de lignes pour des raisons de performance.")
            
            st.session_state.data = df
            
            st.subheader("Aperçu des données (5 premières lignes)")
            st.markdown("""
                <div class="result-box">
                    <h4>Aperçu des données</h4>
                    {}
                </div>
            """.format(df.head(5).to_html(classes="styled-table", index=False)), unsafe_allow_html=True)
            
            st.subheader("Résumé statistique")
            st.markdown("""
                <div class="result-box">
                    <h4>Résumé statistique</h4>
                    {}
                </div>
            """.format(df.describe(include='all').to_html(classes="styled-table")), unsafe_allow_html=True)
        
        except Exception as e:
            st.error(f"Erreur lors de l'importation : {str(e)}")

# --- Page: Test des moyennes ---
elif selected == "Test des moyennes":
    st.header("Test d'égalité des moyennes")
    
    if st.session_state.data is None:
        st.warning("Veuillez d'abord importer un fichier de données.")
    else:
        df = st.session_state.data
        
        # Variable selection
        numeric_cols = df.select_dtypes(include=['int64', 'float64']).columns.tolist()
        categorical_cols = [col for col in df.select_dtypes(include=['category']).columns if df[col].nunique() == 2]
        
        col1, col2 = st.columns([1, 1])
        with col1:
            quant_var = st.selectbox("Variable quantitative:", options=numeric_cols, key="quant_var")
        with col2:
            qual_var = st.selectbox("Variable qualitative (2 modalités):", options=categorical_cols, key="qual_var")
        
        # Buttons for actions
        col1, col2, col3, col4, col5 = st.columns(5)
        with col1:
            plot_button = st.button("Créer le boxplot", key="create_plot")
        with col2:
            stats_button = st.button("Calculer les statistiques", key="calc_stats")
        with col3:
            norm_button = st.button("Test de normalité", key="test_normality")
        with col4:
            var_button = st.button("Test des variances", key="test_variance")
        with col5:
            means_button = st.button("Test des moyennes", key="test_means")
        
        # Boxplot
        if plot_button and quant_var and qual_var:
            error = validate_means_data(df, quant_var, qual_var)
            if error:
                st.error(error)
            else:
                fig = px.box(df, x=qual_var, y=quant_var, title=f"Comparaison de {quant_var} par {qual_var}",
                             color=qual_var, color_discrete_sequence=['#00ffff', '#00ff88'])
                fig.update_layout(
                    plot_bgcolor='#1a1a2e',
                    paper_bgcolor='#1a1a2e',
                    font_color='#e0e6ed',
                    title_font_color='#00ffff',
                    xaxis_title=qual_var,
                    yaxis_title=quant_var
                )
                st.plotly_chart(fig)
        
        # Descriptive statistics
        if stats_button and quant_var and qual_var:
            error = validate_means_data(df, quant_var, qual_var)
            if error:
                st.error(error)
            else:
                grouped = df.groupby(qual_var)[quant_var]
                means = grouped.mean().to_frame(name="Moyenne").reset_index()
                stds = grouped.std().to_frame(name="Écart-type").reset_index()
                quantiles = grouped.quantile([0, 0.25, 0.5, 0.75, 1]).unstack().reset_index()
                quantiles.columns = [qual_var, "Quantile", "Valeur"]
                
                st.subheader("Statistiques descriptives par groupe")
                st.markdown("""
                    <div class="result-box">
                        <h4>Moyennes</h4>
                        {}
                    </div>
                """.format(means.to_html(classes="styled-table", index=False)), unsafe_allow_html=True)
                st.markdown("""
                    <div class="result-box">
                        <h4>Écarts-types</h4>
                        {}
                    </div>
                """.format(stds.to_html(classes="styled-table", index=False)), unsafe_allow_html=True)
                st.markdown("""
                    <div class="result-box">
                        <h4>Quantiles</h4>
                        {}
                    </div>
                """.format(quantiles.to_html(classes="styled-table", index=False)), unsafe_allow_html=True)
        
        # Normality test
        if norm_button and quant_var and qual_var:
            error = validate_means_data(df, quant_var, qual_var)
            if error:
                st.error(error)
            else:
                levels = df[qual_var].cat.categories
                st.subheader("Test de normalité de Shapiro-Wilk")
                
                normality_results = []
                for i, level in enumerate(levels):
                    data_group = df[df[qual_var] == level][quant_var].dropna()
                    if len(data_group) >= 3:
                        stat, p = stats.shapiro(data_group)
                        normality_results.append({
                            "Groupe": level,
                            "Statistique": f"{stat:.4f}",
                            "p-value": f"{p:.4f}"
                        })
                        if i == 0:
                            st.session_state.normality_group1 = p > 0.05
                        else:
                            st.session_state.normality_group2 = p > 0.05
                    else:
                        normality_results.append({
                            "Groupe": level,
                            "Statistique": "N/A",
                            "p-value": "Pas assez de données (min. 3 observations)"
                        })
                        if i == 0:
                            st.session_state.normality_group1 = False
                        else:
                            st.session_state.normality_group2 = False
                
                st.markdown("""
                    <div class="result-box">
                        <h4>Résultats du test de normalité</h4>
                        {}
                    </div>
                """.format(pd.DataFrame(normality_results).to_html(classes="styled-table", index=False)), unsafe_allow_html=True)
                
                st.subheader("Conclusions")
                for i, level in enumerate(levels):
                    normality = st.session_state.normality_group1 if i == 0 else st.session_state.normality_group2
                    conclusion = ""
                    if normality is None or not isinstance(normality, bool):
                        conclusion = f"Groupe {level}: Test non valide (données insuffisantes ou échantillon trop petit)"
                    elif normality:
                        conclusion = f"Groupe {level}: p-value > 0.05 => Normalité acceptée"
                    else:
                        conclusion = f"Groupe {level}: p-value < 0.05 => Normalité rejetée"
                    st.markdown(f"""
                        <div class="result-box">
                            <h4>Conclusion pour {level}</h4>
                            <p>{conclusion}</p>
                        </div>
                    """, unsafe_allow_html=True)
        
        # Variance test
        if var_button and quant_var and qual_var:
            error = validate_means_data(df, quant_var, qual_var)
            if error:
                st.error(error)
            else:
                levels = df[qual_var].cat.categories
                group1 = df[df[qual_var] == levels[0]][quant_var].dropna()
                group2 = df[df[qual_var] == levels[1]][quant_var].dropna()
                
                f_stat, p_value = f_test(group1, group2)
                st.session_state.variance_equal = p_value > 0.05
                
                st.subheader("Test d'égalité des variances (F-test)")
                st.markdown(f"""
                    <div class="result-box">
                        <h4>Test d'égalité des variances</h4>
                        <p>Statistique F: {f_stat:.4f}</p>
                        <p>p-value: {p_value:.4f}</p>
                    </div>
                """, unsafe_allow_html=True)
                
                st.subheader("Conclusion")
                conclusion = ""
                if not isinstance(p_value, (int, float)) or np.isnan(p_value):
                    conclusion = "Test non valide (données insuffisantes ou variances non calculables)"
                elif st.session_state.variance_equal:
                    conclusion = "p-value > 0.05 => Égalité des variances acceptée (homoscédasticité)"
                else:
                    conclusion = "p-value < 0.05 => Égalité des variances rejetée (hétéroscédasticité)"
                st.markdown(f"""
                    <div class="result-box">
                        <h4>Conclusion</h4>
                        <p>{conclusion}</p>
                    </div>
                """, unsafe_allow_html=True)
        
        # Means test
        if means_button and quant_var and qual_var:
            error = validate_means_data(df, quant_var, qual_var)
            if error:
                st.error(error)
            elif st.session_state.normality_group1 is None or st.session_state.normality_group2 is None or st.session_state.variance_equal is None:
                st.error("Veuillez d'abord effectuer les tests de normalité et d'égalité des variances.")
            else:
                levels = df[qual_var].cat.categories
                group1 = df[df[qual_var] == levels[0]][quant_var].dropna()
                group2 = df[df[qual_var] == levels[1]][quant_var].dropna()
                both_normal = st.session_state.normality_group1 and st.session_state.normality_group2
                
                st.subheader("Test d'égalité des moyennes")
                if both_normal and st.session_state.variance_equal:
                    test_name = "t de Student"
                    stat, p = stats.ttest_ind(group1, group2, equal_var=True)
                elif both_normal:
                    test_name = "Welch"
                    stat, p = stats.ttest_ind(group1, group2, equal_var=False)
                else:
                    test_name = "Wilcoxon"
                    stat, p = stats.ranksums(group1, group2)
                
                st.markdown(f"""
                    <div class="result-box">
                        <h4>Test {test_name}</h4>
                        <p>Variable quantitative: {quant_var}</p>
                        <p>Variable qualitative: {qual_var}</p>
                        <p>Statistique: {stat:.4f}</p>
                        <p>p-value: {p:.4f}</p>
                        <p><strong>Conclusion:</strong> {'p-value < 0.05 => Différence des moyennes significative' if p < 0.05 else 'p-value >= 0.05 => Égalité des moyennes acceptée'}</p>
                    </div>
                """, unsafe_allow_html=True)
                
                if p < 0.05:
                    st.subheader("Tests directionnels")
                    # Greater test
                    if both_normal and st.session_state.variance_equal:
                        stat_g, p_g = stats.ttest_ind(group1, group2, equal_var=True, alternative='greater')
                    elif both_normal:
                        stat_g, p_g = stats.ttest_ind(group1, group2, equal_var=False, alternative='greater')
                    else:
                        stat_g, p_g = stats.ranksums(group1, group2, alternative='greater')
                    
                    conclusion_g = "Test (supériorité): Test non valide" if not isinstance(p_g, (int, float)) or np.isnan(p_g) else \
                        f"Test (supériorité): p-value = {p_g:.4f} > 0.05 => Égalité des moyennes" if p_g > 0.05 else \
                        f"Test (supériorité): p-value = {p_g:.4f} < 0.05 => La moyenne de {levels[0]} est supérieure à celle de {levels[1]}"
                    
                    st.markdown(f"""
                        <div class="result-box">
                            <h4>Test 1: Moyenne de {levels[0]} > Moyenne de {levels[1]}</h4>
                            <p>Statistique: {stat_g:.4f}</p>
                            <p>p-value: {p_g:.4f}</p>
                            <p><strong>Conclusion:</strong> {conclusion_g}</p>
                        </div>
                    """, unsafe_allow_html=True)
                    
                    # Less test
                    if both_normal and st.session_state.variance_equal:
                        stat_l, p_l = stats.ttest_ind(group1, group2, equal_var=True, alternative='less')
                    elif both_normal:
                        stat_l, p_l = stats.ttest_ind(group1, group2, equal_var=False, alternative='less')
                    else:
                        stat_l, p_l = stats.ranksums(group1, group2, alternative='less')
                    
                    conclusion_l = "Test (infériorité): Test non valide" if not isinstance(p_l, (int, float)) or np.isnan(p_l) else \
                        f"Test (infériorité): p-value = {p_l:.4f} > 0.05 => Égalité des moyennes" if p_l > 0.05 else \
                        f"Test (infériorité): p-value = {p_l:.4f} < 0.05 => La moyenne de {levels[0]} est inférieure à celle de {levels[1]}"
                    
                    st.markdown(f"""
                        <div class="result-box">
                            <h4>Test 2: Moyenne de {levels[0]} < Moyenne de {levels[1]}</h4>
                            <p>Statistique: {stat_l:.4f}</p>
                            <p>p-value: {p_l:.4f}</p>
                            <p><strong>Conclusion:</strong> {conclusion_l}</p>
                        </div>
                    """, unsafe_allow_html=True)

# --- Page: Test des proportions ---
elif selected == "Test des proportions":
    st.header("Test d'égalité des proportions")
    
    if st.session_state.data is None:
        st.warning("Veuillez d'abord importer un fichier de données.")
    else:
        df = st.session_state.data
        
        # Variable selection
        categorical_cols = [col for col in df.select_dtypes(include=['category']).columns if df[col].nunique() == 2]
        
        col1, col2 = st.columns([1, 1])
        with col1:
            var1 = st.selectbox("Variable qualitative 1 (lignes, 2 modalités):", options=categorical_cols, key="var1_select")
        with col2:
            var2 = st.selectbox("Variable qualitative 2 (colonnes, 2 modalités):", options=categorical_cols, key="var2_select")
        
        margin_choice = st.radio("Calculer les effectifs marginaux pour :", ["Lignes", "Colonnes"], index=1)
        margin = 1 if margin_choice == "Lignes" else 2
        
        st.subheader("Saisie manuelle pour le test de proportion")
        st.markdown("Choisissez les valeurs dans les tableaux affichés ci-dessous.")
        col1, col2 = st.columns([1, 1])
        with col1:
            success1 = st.number_input("Nombre de 'succès' - Groupe 1", min_value=0, value=0, step=1)
            total1 = st.number_input("Taille totale - Groupe 1", min_value=1, value=1, step=1)
        with col2:
            success2 = st.number_input("Nombre de 'succès' - Groupe 2", min_value=0, value=0, step=1)
            total2 = st.number_input("Taille totale - Groupe 2", min_value=1, value=1, step=1)
        
        test_button = st.button("Effectuer le test des proportions", key="test_proportions")
        
        # Contingency table
        if var1 and var2:
            error = validate_props_data(df, var1, var2)
            if error:
                st.error(error)
            else:
                st.subheader("Tableau de contingence")
                st.markdown("Utilisez les 4 valeurs de ce tableau pour 'Nombre de succès'.")
                contingency = pd.crosstab(df[var1], df[var2])
                st.markdown("""
                    <div class="result-box">
                        <h4>Tableau de contingence</h4>
                        {}
                    </div>
                """.format(contingency.to_html(classes="styled-table")), unsafe_allow_html=True)
                
                st.subheader("Tableau des effectifs marginaux")
                st.markdown("Utilisez les valeurs de ce tableau pour 'Taille totale'.")
                marginal = contingency.sum(axis=1 if margin == 2 else 0)
                st.markdown("""
                    <div class="result-box">
                        <h4>Effectifs marginaux</h4>
                        {}
                    </div>
                """.format(marginal.to_frame().to_html(classes="styled-table")), unsafe_allow_html=True)
                
                st.subheader("Vérification de la condition de Cochran")
                chi2, p, _, expected = stats.chi2_contingency(contingency)
                st.markdown("""
                    <div class="result-box">
                        <h4>Effectifs attendus (Condition de Cochran/Khi-deux)</h4>
                        {}
                    </div>
                """.format(pd.DataFrame(expected, index=contingency.index, columns=contingency.columns).to_html(classes="styled-table")), unsafe_allow_html=True)
        
        # Proportion test
        if test_button:
            if success1 > total1 or success2 > total2:
                st.error("Erreur : Le nombre de succès ne peut pas être supérieur à la taille totale.")
            else:
                st.subheader("Résultat du test de proportion")
                prop1 = success1 / total1 if total1 > 0 else 0
                prop2 = success2 / total2 if total2 > 0 else 0
                stat, p = proportions_ztest([success1, success2], [total1, total2])
                st.session_state.prop_test_result = {"stat": stat, "p": p}
                st.session_state.success1 = success1
                st.session_state.total1 = total1
                st.session_state.success2 = success2
                st.session_state.total2 = total2
                
                st.markdown(f"""
                    <div class="result-box">
                        <h4>Test de Proportion</h4>
                        <p>Groupe 1 - Succès: {success1}, Total: {total1}, Proportion: {prop1:.4f}</p>
                        <p>Groupe 2 - Succès: {success2}, Total: {total2}, Proportion: {prop2:.4f}</p>
                        <p>Statistique: {stat:.4f}</p>
                        <p>p-value: {p:.4f}</p>
                        <p><strong>Conclusion:</strong> {'p-value < 0.05. Les proportions sont significativement différentes.' if p < 0.05 else 'p-value >= 0.05. Les proportions ne sont pas significativement différentes.'}</p>
                    </div>
                """, unsafe_allow_html=True)
                
                if p < 0.05:
                    st.subheader("Tests alternatifs")
                    # Greater test
                    stat_g, p_g = proportions_ztest([success1, success2], [total1, total2], alternative='larger')
                    st.markdown(f"""
                        <div class="result-box">
                            <h4>Test unilatéral droit (proportion 1 > proportion 2)</h4>
                            <p>Statistique: {stat_g:.4f}</p>
                            <p>p-value: {p_g:.4f}</p>
                            <p><strong>Conclusion:</strong> {'La proportion 1 est significativement supérieure à la proportion 2.' if p_g < 0.05 else 'La proportion 1 n\'est pas significativement supérieure à la proportion 2.'}</p>
                        </div>
                    """, unsafe_allow_html=True)
                    
                    # Less test
                    stat_l, p_l = proportions_ztest([success1, success2], [total1, total2], alternative='smaller')
                    st.markdown(f"""
                        <div class="result-box">
                            <h4>Test unilatéral gauche (proportion 1 < proportion 2)</h4>
                            <p>Statistique: {stat_l:.4f}</p>
                            <p>p-value: {p_l:.4f}</p>
                            <p><strong>Conclusion:</strong> {'La proportion 1 est significativement inférieure à la proportion 2.' if p_l < 0.05 else 'La proportion 1 n\'est pas significativement inférieure à la proportion 2.'}</p>
                        </div>
                    """, unsafe_allow_html=True)

# --- Page: Résultats combinés ---
elif selected == "Résultats combinés":
    st.header("Résultats combinés")
    
    if st.session_state.data is None:
        st.warning("Veuillez d'abord importer un fichier de données.")
    else:
        df = st.session_state.data
        
        # Means test results
        st.subheader("Résultats du test d'égalité des moyennes")
        if st.session_state.normality_group1 is None or st.session_state.normality_group2 is None or st.session_state.variance_equal is None:
            st.markdown("""
                <div class="result-box">
                    <h4>Test d'égalité des moyennes</h4>
                    <p><strong>Erreur:</strong> Veuillez d'abord effectuer les tests de normalité et d'égalité des variances.</p>
                </div>
            """, unsafe_allow_html=True)
        else:
            quant_var = st.session_state.get("quant_var")
            qual_var = st.session_state.get("qual_var")
            if quant_var and qual_var:
                error = validate_means_data(df, quant_var, qual_var)
                if error:
                    st.markdown(f"""
                        <div class="result-box">
                            <h4>Test d'égalité des moyennes</h4>
                            <p><strong>Erreur:</strong> {error}</p>
                        </div>
                    """, unsafe_allow_html=True)
                else:
                    levels = df[qual_var].cat.categories
                    group1 = df[df[qual_var] == levels[0]][quant_var].dropna()
                    group2 = df[df[qual_var] == levels[1]][quant_var].dropna()
                    both_normal = st.session_state.normality_group1 and st.session_state.normality_group2
                    
                    if both_normal and st.session_state.variance_equal:
                        test_name = "t de Student"
                        stat, p = stats.ttest_ind(group1, group2, equal_var=True)
                    elif both_normal:
                        test_name = "Welch"
                        stat, p = stats.ttest_ind(group1, group2, equal_var=False)
                    else:
                        test_name = "Wilcoxon"
                        stat, p = stats.ranksums(group1, group2)
                    
                    st.markdown(f"""
                        <div class="result-box">
                            <h4>Test d'égalité des moyennes ({test_name})</h4>
                            <p>Variable quantitative: {quant_var}</p>
                            <p>Variable qualitative: {qual_var}</p>
                            <p>Statistique: {stat:.4f}</p>
                            <p>p-value: {p:.4f}</p>
                            <p><strong>Conclusion:</strong> {'p-value < 0.05 => Différence des moyennes significative' if p < 0.05 else 'p-value >= 0.05 => Égalité des moyennes acceptée'}</p>
                        </div>
                    """, unsafe_allow_html=True)
        
        # Proportion test results
        st.subheader("Résultats du test d'égalité des proportions")
        if st.session_state.prop_test_result is None:
            st.markdown("""
                <div class="result-box">
                    <h4>Test d'égalité des proportions</h4>
                    <p><strong>Erreur:</strong> Veuillez d'abord effectuer le test des proportions.</p>
                </div>
            """, unsafe_allow_html=True)
        else:
            stat = st.session_state.prop_test_result["stat"]
            p = st.session_state.prop_test_result["p"]
            success1 = st.session_state.get("success1", 0)
            total1 = st.session_state.get("total1", 1)
            success2 = st.session_state.get("success2", 0)
            total2 = st.session_state.get("total2", 1)
            prop1 = success1 / total1 if total1 > 0 else 0
            prop2 = success2 / total2 if total2 > 0 else 0
            st.markdown(f"""
                <div class="result-box">
                    <h4>Test d'égalité des proportions</h4>
                    <p>Groupe 1 - Succès: {success1}, Total: {total1}, Proportion: {prop1:.4f}</p>
                    <p>Groupe 2 - Succès: {success2}, Total: {total2}, Proportion: {prop2:.4f}</p>
                    <p>Statistique: {stat:.4f}</p>
                    <p>p-value: {p:.4f}</p>
                    <p><strong>Conclusion:</strong> {'p-value < 0.05. Les proportions sont significativement différentes.' if p < 0.05 else 'p-value >= 0.05. Les proportions ne sont pas significativement différentes.'}</p>
                </div>
            """, unsafe_allow_html=True)
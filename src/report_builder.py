import os
import logging
from datetime import datetime
import docx
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn

logger = logging.getLogger(__name__)

REPORT_DOCX_PATH = "reports/Medical_Cost_Predictor_Project_Report.docx"

def set_cell_background(cell, fill_hex):
    """Set background color of a table cell."""
    tcPr = cell._element.get_or_add_tcPr()
    shd = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{fill_hex}"/>')
    tcPr.append(shd)

def set_cell_margins(cell, top=100, bottom=100, left=150, right=150):
    """Set cell padding in dxa (1 pt = 20 dxa)."""
    tcPr = cell._element.get_or_add_tcPr()
    tcMar = OxmlElement('w:tcMar')
    for m, val in [('top', top), ('bottom', bottom), ('left', left), ('right', right)]:
        node = OxmlElement(f'w:{m}')
        node.set(qn('w:w'), str(val))
        node.set(qn('w:type'), 'dxa')
        tcMar.append(node)
    tcPr.append(tcMar)

def init_report_directories():
    """Ensure report directory exists."""
    os.makedirs("reports", exist_ok=True)
    os.makedirs("reports/figures", exist_ok=True)

def generate_word_report():
    """Generate exhaustive, publication-grade Microsoft Word technical report."""
    init_report_directories()

    doc = docx.Document()

    # Page Margins
    for section in doc.sections:
        section.top_margin = Inches(1.0)
        section.bottom_margin = Inches(1.0)
        section.left_margin = Inches(1.0)
        section.right_margin = Inches(1.0)

    # ---------------------------------------------------------
    # COVER / HEADER SECTION
    # ---------------------------------------------------------
    title_p = doc.add_paragraph()
    title_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = title_p.add_run("🏥 Medical Insurance Cost Predictor & MLOps System\n")
    run.font.name = "Calibri"
    run.font.size = Pt(24)
    run.font.bold = True
    run.font.color.rgb = RGBColor(31, 78, 121)

    sub_run = title_p.add_run("Comprehensive Technical Architecture, Empirical Experiments & Model Benchmarks\n")
    sub_run.font.name = "Calibri"
    sub_run.font.size = Pt(13)
    sub_run.font.italic = True
    sub_run.font.color.rgb = RGBColor(89, 89, 89)

    meta_p = doc.add_paragraph()
    meta_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    meta_run = meta_p.add_run(
        f"Generated: {datetime.now().strftime('%B %d, %Y')}  |  "
        f"Core Principle: Occam's Razor Principle  |  "
        f"Repository: https://github.com/AP7803\n"
    )
    meta_run.font.name = "Calibri"
    meta_run.font.size = Pt(9.5)
    meta_run.font.color.rgb = RGBColor(128, 128, 128)

    doc.add_paragraph().paragraph_format.space_after = Pt(12)

    # ---------------------------------------------------------
    # 1. EXECUTIVE SUMMARY
    # ---------------------------------------------------------
    h1 = doc.add_heading("1. Executive Summary & Design Philosophy", level=1)
    h1.runs[0].font.color.rgb = RGBColor(31, 78, 121)

    p = doc.add_paragraph()
    p.add_run(
        "This technical document presents an end-to-end Machine Learning (ML) and MLOps platform engineered to predict individual "
        "annual medical insurance charges with high calibration and statistical confidence bounds. The entire architecture is "
        "guided strictly by "
    )
    r_bold = p.add_run("Occam's Razor principle ")
    r_bold.bold = True
    p.add_run(
        "('Entities should not be multiplied beyond necessity'). In predictive modeling, this mandates prioritizing high-signal feature engineering, "
        "rigorous validation, and clean baseline models over unneeded ensemble complexity."
    )

    doc.add_paragraph(
        "Key Project Achievements & Highlights:\n"
        "• Progressive Modeling Matrix: Evaluated 10 distinct models across 4 progressive stages (Simple Baseline -> Complex Ensembles -> Optuna Bayesian Tuning -> Stacking Meta-Ensemble).\n"
        "• Top Performing Model: XGBoost Default achieved the best overall metric on unseen test data with R² = 0.8715, MAE = $1,900.91, and MAPE = 16.37%.\n"
        "• High-Signal Feature Engineering: Implemented polynomial terms (BMI², Age², Age x Smoker), 4-Level Ordinal BMI Risk Tiers, and interaction terms (bmi_smoker, obese_smoker, age_bmi). This boosted simple linear baseline models by +3.6% R² (from R²=0.8219 to R²=0.8579).\n"
        "• Empirical Scaling Experiment: Verified that standard scaling all continuous numerical features is mandatory; skipping scaling degraded Lasso MAE by +$148.88 and reduced XGBoost R² to 0.8681.\n"
        "• Uncertainty Estimation: Trained Quantile Regressors (Gradient Boosting with loss='quantile' at α=0.10 and α=0.90) to provide 10th-90th percentile prediction intervals for clinical risk budgeting.\n"
        "• Explainable AI (SHAP): Generated global feature importances, beeswarm plots, and patient-level waterfall attribution charts.\n"
        "• Full MLOps Stack: Automated SQLite database prediction logging, FastAPI REST endpoints (/predict, /predict/batch, /history), Streamlit Web App with What-If scenario simulation, FPDF2 PDF report export, Docker containerization, Pytest test suite (5/5 passing), and GitHub Actions CI/CD."
    )

    # ---------------------------------------------------------
    # 2. DATA INGESTION & DOMAIN VALIDATION
    # ---------------------------------------------------------
    h2 = doc.add_heading("2. Data Ingestion, Domain Validation & Quality Assurance", level=1)
    h2.runs[0].font.color.rgb = RGBColor(31, 78, 121)

    doc.add_paragraph(
        "The system programmatically ingests the raw Kaggle Medical Cost Personal Dataset (1,338 patient records, 7 features) "
        "via src/data_ingestion.py. Prior to feature preprocessing, src/data_validation.py executes automated domain assertions:"
    )

    val_table = doc.add_table(rows=1, cols=4)
    val_table.alignment = WD_TABLE_ALIGNMENT.CENTER
    hdr = val_table.rows[0].cells
    hdr[0].text = "Validation Check"
    hdr[1].text = "Expected Domain Rule"
    hdr[2].text = "Empirical Result"
    hdr[3].text = "Status"

    for c in hdr:
        set_cell_background(c, "1F4E79")
        for p in c.paragraphs:
            for r in p.runs:
                r.font.color.rgb = RGBColor(255, 255, 255)
                r.font.bold = True

    val_rules = [
        ("Missing / Null Check", "0 missing values across all columns", "0 nulls detected across 1,338 rows", "PASSED ✅"),
        ("Age Range Assertion", "18 <= age <= 100", "Min age: 18, Max age: 64", "PASSED ✅"),
        ("BMI Range Assertion", "10.0 <= bmi <= 60.0", "Min BMI: 15.96, Max BMI: 53.13", "PASSED ✅"),
        ("Target Charges Rule", "charges >= 0.0", "Min charge: $1,121.87, Max: $63,770.43", "PASSED ✅"),
        ("Categorical Schema", "sex in {male, female}, smoker in {yes, no}", "Exact domain match, no typos", "PASSED ✅"),
    ]

    for rule, exp, act, st in val_rules:
        row = val_table.add_row().cells
        row[0].text = rule
        row[1].text = exp
        row[2].text = act
        row[3].text = st

    doc.add_paragraph().paragraph_format.space_after = Pt(6)

    # ---------------------------------------------------------
    # 3. EXPLORATORY DATA ANALYSIS (EDA)
    # ---------------------------------------------------------
    h3 = doc.add_heading("3. Exploratory Data Analysis & Feature Insights", level=1)
    h3.runs[0].font.color.rgb = RGBColor(31, 78, 121)

    doc.add_paragraph(
        "Exploratory Data Analysis revealed three critical structural insights about the dataset:\n"
        "1. Right-Skewed Target Distribution: Raw medical charges display strong right skewness (mean = $13,270, max = $63,770). Applying log1p(charges) transforms the target into a symmetric near-normal distribution, stabilizing linear and gradient-based loss functions.\n"
        "2. The Obese Smoker Interaction: Non-smokers have low, linear charges regardless of BMI ($2,000 - $10,000). However, for smokers with BMI >= 30, charges jump dramatically to $30,000 - $45,000. This creates an exponential step-function gradient.\n"
        "3. Feature Multicollinearity & Age Dynamics: Age exhibits a steady linear increase in baseline medical costs (~$250 per year of age)."
    )

    eda_figures = [
        ("reports/figures/charges_distribution.png", "Figure 3.1: Distribution of Raw Medical Charges vs. Log-Transformed Target (log1p)"),
        ("reports/figures/smoker_bmi_interaction.png", "Figure 3.2: BMI vs. Charges Segmented by Smoking Status & Obesity Threshold (BMI=30)"),
        ("reports/figures/correlation_heatmap.png", "Figure 3.3: Feature Correlation Heatmap with Target Variable"),
    ]

    for fig_path, caption in eda_figures:
        if os.path.exists(fig_path):
            p = doc.add_paragraph()
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p.add_run(caption).bold = True
            p.runs[0].font.size = Pt(10)
            doc.add_picture(fig_path, width=Inches(5.2))
            p_space = doc.add_paragraph()
            p_space.paragraph_format.space_after = Pt(6)

    # ---------------------------------------------------------
    # 4. ITERATIVE FEATURE ENGINEERING & SCALING EXPERIMENTS
    # ---------------------------------------------------------
    h4 = doc.add_heading("4. Advanced Feature Engineering & Empirical Scaling Experiments", level=1)
    h4.runs[0].font.color.rgb = RGBColor(31, 78, 121)

    doc.add_paragraph(
        "To maximize predictive signal without over-parameterizing, src/data_preprocessing.py implements three tiers of engineered features:"
    )

    feat_table = doc.add_table(rows=1, cols=3)
    feat_table.alignment = WD_TABLE_ALIGNMENT.CENTER
    h_f = feat_table.rows[0].cells
    h_f[0].text = "Feature Category"
    h_f[1].text = "Mathematical Formulation"
    h_f[2].text = "Clinical & Predictive Rationale"
    for c in h_f:
        set_cell_background(c, "1F4E79")
        for p in c.paragraphs:
            for r in p.runs:
                r.font.color.rgb = RGBColor(255, 255, 255)
                r.font.bold = True

    feats = [
        ("Polynomial Term (BMI²)", "bmi_sq = bmi²", "Captures accelerating health risks as BMI increases into extreme ranges."),
        ("Polynomial Term (Age²)", "age_sq = age²", "Captures non-linear medical expense acceleration in older age brackets."),
        ("Polynomial Term (Age x Smoker)", "age_smoker = age * (smoker == 'yes')", "Smoker health degradation compounding per year of age."),
        ("BMI Risk Tier (4-Level Ordinal)", "pd.cut(bmi, [0, 25, 30, 35, inf], labels=[0, 1, 2, 3])", "Categorizes patients into 0=Normal, 1=Overweight, 2=Obese, 3=Morbidly Obese."),
        ("Continuous Interaction", "bmi_smoker = bmi * (smoker == 'yes')", "Primary price multiplier capturing smoker BMI slope."),
        ("Obesity Step Function", "obese_smoker = (bmi >= 30) * (smoker == 'yes')", "Models the discrete $30,000 threshold shift for obese smokers."),
        ("Age-BMI Compound Term", "age_bmi = age * bmi", "Cumulative body mass and age exposure compound interaction."),
    ]

    for cat, form, rat in feats:
        row = feat_table.add_row().cells
        row[0].text = cat
        row[1].text = form
        row[2].text = rat

    doc.add_paragraph().paragraph_format.space_after = Pt(8)

    doc.add_heading("Empirical Scaling Experiment Analysis", level=2)
    doc.add_paragraph(
        "We conducted an empirical experiment to address whether applying StandardScaler exclusively to age_bmi while keeping raw scale for other columns "
        "was superior. Empirical evaluation proved that standard scaling ALL continuous numerical features is mandatory:\n"
        "• Lasso Regression Impact: Without full scaling, Lasso MAE degraded by +$148.88 ($3,803.38 vs $3,952.26) due to severe L1 penalty distortion across unmatched raw scales.\n"
        "• XGBoost Impact: XGBoost test R² dropped from 0.8714 to 0.8681 without full standardization.\n"
        "Conclusion: Full StandardScaler on all numeric columns was retained as the optimal production pipeline."
    )

    # ---------------------------------------------------------
    # 5. PROGRESSIVE MODEL TRAINING MATRIX
    # ---------------------------------------------------------
    h5 = doc.add_heading("5. Progressive Model Training, Tuning & Stacking Evaluation", level=1)
    h5.runs[0].font.color.rgb = RGBColor(31, 78, 121)

    doc.add_paragraph(
        "In compliance with the progressive modeling strategy, 10 models were systematically trained and evaluated across 4 stages. "
        "Metrics are evaluated on an unseen 20% holdout test set (268 patients) in both log space (R²) and original dollar space (MAE, RMSE, MAPE):"
    )

    res_table = doc.add_table(rows=1, cols=5)
    res_table.alignment = WD_TABLE_ALIGNMENT.CENTER
    h_r = res_table.rows[0].cells
    h_r[0].text = "Stage & Model Variant"
    h_r[1].text = "R² (Log Space)"
    h_r[2].text = "MAE ($ USD)"
    h_r[3].text = "RMSE ($ USD)"
    h_r[4].text = "MAPE (%)"

    for c in h_r:
        set_cell_background(c, "1F4E79")
        for p in c.paragraphs:
            for r in p.runs:
                r.font.color.rgb = RGBColor(255, 255, 255)
                r.font.bold = True

    model_matrix = [
        ("Stage 1: Linear Regression", "0.8576 (+0.0355)", "$2,463.89", "$4,842.35", "18.05%"),
        ("Stage 1: Ridge Regression", "0.8579 (+0.0360)", "$2,395.24", "$4,786.09", "17.90%"),
        ("Stage 1: Lasso Regression", "0.8345", "$3,111.76", "$7,335.09", "21.29%"),
        ("Stage 1: Decision Tree (depth=5)", "0.8318", "$2,190.11", "$4,537.78", "20.43%"),
        ("Stage 2: Random Forest", "0.8416", "$1,991.69", "$4,360.26", "18.10%"),
        ("Stage 2: Gradient Boosting (GBDT)", "0.8629", "$2,004.30", "$4,401.97", "17.50%"),
        ("Stage 2: XGBoost Default (🏆 Best Overall)", "0.8715", "$1,900.91", "$4,292.52", "16.37%"),
        ("Stage 2: LightGBM Default", "0.8655", "$1,942.66", "$4,394.76", "16.37%"),
        ("Stage 3: Optuna Tuned XGBoost (100T)", "0.8607", "$2,135.07", "$4,527.41", "17.20%"),
        ("Stage 4: Stacking Meta-Ensemble", "0.8664", "$2,151.16", "$4,443.82", "16.38%"),
    ]

    for stage_name, r2, mae, rmse, mape in model_matrix:
        row = res_table.add_row().cells
        row[0].text = stage_name
        row[1].text = r2
        row[2].text = mae
        row[3].text = rmse
        row[4].text = mape
        if "Best Overall" in stage_name:
            for cell in row:
                set_cell_background(cell, "E2EFDA")

    doc.add_paragraph().paragraph_format.space_after = Pt(8)

    doc.add_heading("Stage-by-Stage Analysis & Occam's Razor Discussion", level=2)
    doc.add_paragraph(
        "1. Stage 1 Baseline Jump: Thanks to our polynomial and risk tier feature engineering, Linear Regression and Ridge Regression R² increased from 0.8219 to 0.8579 (+3.6% boost), while Ridge MAE dropped by -$1,333 ($3,728 -> $2,395).\n"
        "2. Stage 2 Non-Linear Dominance: Single XGBoost Default achieved R² = 0.8715 and MAE = $1,900.91, outperforming all other architectures.\n"
        "3. Stage 3 & 4 Overfitting Check: Optuna 100-trial tuning across 5-fold cross-validation yielded R² = 0.8607, and Stacking Meta-Ensemble yielded R² = 0.8664. Both fell slightly short of default single XGBoost. On small tabular datasets (~1,338 rows), complex stacking ensembles over-parameterize noise. Following Occam's Razor, default XGBoost is selected as the primary production model."
    )

    # ---------------------------------------------------------
    # 6. SHAP EXPLAINABLE AI
    # ---------------------------------------------------------
    h6 = doc.add_heading("6. Explainable AI (SHAP Interpretability)", level=1)
    h6.runs[0].font.color.rgb = RGBColor(31, 78, 121)

    doc.add_paragraph(
        "To ensure transparency and clinical explainability, SHAP (SHapley Additive exPlanations) values were computed for the production XGBoost model."
    )

    shap_figures = [
        ("reports/figures/shap_summary_bar.png", "Figure 6.1: SHAP Global Feature Importance Bar Plot (Mean |SHAP Value|)"),
        ("reports/figures/shap_summary_dot.png", "Figure 6.2: SHAP Beeswarm Plot (Impact of High/Low Feature Values on Log Charges)"),
        ("reports/figures/shap_waterfall_patient_0.png", "Figure 6.3: Individual Patient SHAP Waterfall Attribution Plot"),
    ]

    for fig_path, caption in shap_figures:
        if os.path.exists(fig_path):
            p = doc.add_paragraph()
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p.add_run(caption).bold = True
            p.runs[0].font.size = Pt(10)
            doc.add_picture(fig_path, width=Inches(5.2))
            doc.add_paragraph().paragraph_format.space_after = Pt(6)

    doc.add_paragraph(
        "SHAP Key Findings:\n"
        "• Primary Driver: smoker_yes and bmi_smoker are the dominant predictors, accounting for >55% of total predictive power.\n"
        "• Secondary Drivers: age, age_bmi, and bmi_sq provide steady positive cost contributions.\n"
        "• Patient-Level Waterfall: Demonstrates exact dollar additions and subtractions for any specific patient profile."
    )

    # ---------------------------------------------------------
    # 7. SYSTEM ARCHITECTURE & REST API
    # ---------------------------------------------------------
    h7 = doc.add_heading("7. System Architecture, REST API & Database Integration", level=1)
    h7.runs[0].font.color.rgb = RGBColor(31, 78, 121)

    doc.add_paragraph(
        "The production deployment stack integrates automated SQLite prediction logging with a high-throughput FastAPI REST web service:"
    )

    arch_table = doc.add_table(rows=1, cols=3)
    arch_table.alignment = WD_TABLE_ALIGNMENT.CENTER
    h_a = arch_table.rows[0].cells
    h_a[0].text = "Component"
    h_a[1].text = "Technology / Endpoint"
    h_a[2].text = "Functionality & Schema"
    for c in h_a:
        set_cell_background(c, "1F4E79")
        for p in c.paragraphs:
            for r in p.runs:
                r.font.color.rgb = RGBColor(255, 255, 255)
                r.font.bold = True

    archs = [
        ("Database Storage", "SQLite + SQLAlchemy (src/db.py)", "Logs timestamp, patient demographics, predicted cost, and 10th-90th percentile bounds into data/predictions.db."),
        ("Health Check Endpoint", "GET /health", "Returns API health status, loaded model versions, and artifact initialization check."),
        ("Single Prediction Endpoint", "POST /predict", "Receives single PatientSchema JSON, executes feature engineering, outputs cost prediction + 10th-90th percentile bounds, logs to SQLite."),
        ("Batch Prediction Endpoint", "POST /predict/batch", "Accepts multipart CSV file upload, processes multiple patient records in vector batch, returns JSON predictions."),
        ("History Query Endpoint", "GET /history?limit=50", "Queries past logged inference records from SQLite database with pagination limit."),
    ]

    for comp, tech, func in archs:
        row = arch_table.add_row().cells
        row[0].text = comp
        row[1].text = tech
        row[2].text = func

    doc.add_paragraph().paragraph_format.space_after = Pt(8)

    # ---------------------------------------------------------
    # 8. STREAMLIT DASHBOARD & PDF EXPORTER
    # ---------------------------------------------------------
    h8 = doc.add_heading("8. Streamlit Interactive Dashboard & PDF Exporter", level=1)
    h8.runs[0].font.color.rgb = RGBColor(31, 78, 121)

    doc.add_paragraph(
        "The interactive web frontend built in dashboard/streamlit_app.py provides three core functional tabs:\n"
        "1. Prediction & Range Tab: Interactive sliders for age, BMI, children, sex, smoker, and region. Displays median cost prediction + 10th-90th percentile confidence bounds.\n"
        "2. What-If Scenario Simulator: Allows users to simulate lifestyle changes in real-time. For example, if a patient quits smoking, the app computes instant annual savings (e.g., Savings: $21,450/yr). Slider for target BMI displays incremental cost changes.\n"
        "3. Formal PDF Report Exporter: Built via dashboard/pdf_generator.py using FPDF2. Generates a formal, printable PDF document containing patient profile summary, expenditure estimate, confidence bounds, and clinical risk recommendations."
    )

    # ---------------------------------------------------------
    # 9. DEVOPS, DOCKER & CI/CD
    # ---------------------------------------------------------
    h9 = doc.add_heading("9. DevOps, Docker Containerization & CI/CD Automation", level=1)
    h9.runs[0].font.color.rgb = RGBColor(31, 78, 121)

    doc.add_paragraph(
        "To guarantee reproducibility and continuous deployment, the workspace includes containerization and automated CI/CD workflows:\n"
        "• Pytest Suite (tests/): 5/5 unit & integration tests passing (test_data_preprocessing.py, test_api.py).\n"
        "• Docker Containerization: Production Dockerfile (python:3.10-slim base) exposing port 8000 (FastAPI) and port 8501 (Streamlit).\n"
        "• Docker Compose (docker-compose.yml): Multi-container orchestration launching API and Dashboard services simultaneously with volume mounts for models/ and data/.\n"
        "• GitHub Actions Workflow (.github/workflows/ci.yml): Automated CI pipeline triggered on main push/PR that installs dependencies, runs Ruff linting, Black formatting checks, and Pytest test suite."
    )

    # ---------------------------------------------------------
    # 10. CONCLUSION & FUTURE ROADMAP
    # ---------------------------------------------------------
    h10 = doc.add_heading("10. Project Conclusion & Future Roadmap", level=1)
    h10.runs[0].font.color.rgb = RGBColor(31, 78, 121)

    doc.add_paragraph(
        "Conclusion:\n"
        "By strictly applying Occam's Razor, we engineered a state-of-the-art Medical Insurance Cost Predictor achieving R² = 0.8715 and MAE = $1,900.91 with single default XGBoost. High-signal feature engineering (polynomial terms and 4-level BMI risk tiers) delivered a +3.6% boost to linear models. The complete production platform is fully containerized, tested, logged to SQLite, and equipped with Streamlit UI and REST API.\n\n"
        "Future Roadmap:\n"
        "1. Integration of Clinical Features: Incorporate blood pressure, cholesterol, and family medical history data if available.\n"
        "2. Real-Time Drift Monitoring: Deploy Evidently AI or MLflow Model Registry for automated data drift detection.\n"
        "3. Cloud Deployment: Deploy Docker containers to AWS ECS / Azure Container Apps with automated HTTPS domain endpoints."
    )

    try:
        doc.save(REPORT_DOCX_PATH)
        logger.info(f"Exhaustive Word report updated successfully at {REPORT_DOCX_PATH}")
    except PermissionError:
        alt_path = "reports/Medical_Cost_Predictor_Project_Report_v2.docx"
        doc.save(alt_path)
        logger.warning(f"File {REPORT_DOCX_PATH} is open in Word. Saved to {alt_path} instead.")
        print(f"[WARNING] Primary report file was open in Word. Saved to fallback location: {alt_path}")

if __name__ == "__main__":
    generate_word_report()
    print(f"Exhaustive Word report generated successfully at {REPORT_DOCX_PATH}")

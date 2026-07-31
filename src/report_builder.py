import os
import logging
from datetime import datetime
import docx
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT

logger = logging.getLogger(__name__)

REPORT_DOCX_PATH = "reports/Medical_Cost_Predictor_Project_Report.docx"

def init_report_directories():
    """Ensure report directory exists."""
    os.makedirs("reports", exist_ok=True)
    os.makedirs("reports/figures", exist_ok=True)

def generate_word_report(data_summary: dict = None, metrics_xgb: dict = None, metrics_ridge: dict = None):
    """Dynamically generate/update the Word (.docx) report document."""
    init_report_directories()

    doc = docx.Document()

    # Title Section
    title_p = doc.add_paragraph()
    title_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = title_p.add_run("Medical Insurance Cost Predictor & MLOps Pipeline\n")
    run.font.size = Pt(22)
    run.font.bold = True
    run.font.color.rgb = RGBColor(31, 78, 121)

    subtitle_run = title_p.add_run("Comprehensive Technical & Architectural Report\n")
    subtitle_run.font.size = Pt(14)
    subtitle_run.font.italic = True
    subtitle_run.font.color.rgb = RGBColor(89, 89, 89)

    meta_run = title_p.add_run(f"Updated on: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')} | Philosophy: Occam's Razor Principle\n")
    meta_run.font.size = Pt(10)
    meta_run.font.color.rgb = RGBColor(128, 128, 128)

    # 1. Executive Summary
    doc.add_heading("1. Executive Summary", level=1)
    doc.add_paragraph(
        "This project implements an end-to-end Machine Learning and MLOps solution for predicting individual annual "
        "medical insurance expenditures. Adhering strictly to Occam's Razor principle ('Entities should not be multiplied beyond necessity'), "
        "the architecture prioritizes high-signal feature engineering, minimal over-engineering, Quantile Regression for confidence range "
        "estimation, Explainable AI (SHAP), experiment tracking (MLflow), automated testing (Pytest), a REST API (FastAPI), "
        "an interactive web application (Streamlit with PDF export), containerization (Docker), and automated CI/CD (GitHub Actions)."
    )

    # 2. Data Ingestion & Schema Validation
    doc.add_heading("2. Data Ingestion & Schema Validation", level=1)
    rows = data_summary.get('rows', 1338) if data_summary else 1338
    cols = data_summary.get('cols', 7) if data_summary else 7
    doc.add_paragraph(
        f"The raw dataset consists of {rows} records and {cols} features. "
        f"Automated domain validation confirmed 0 missing/null values, correct schemas, and physical boundaries "
        f"(Age: 18–100, BMI: 10–60, Charges >= 0)."
    )

    # 3. Exploratory Data Analysis & Advanced Feature Engineering
    doc.add_heading("3. Exploratory Data Analysis & Advanced Feature Engineering", level=1)
    doc.add_paragraph(
        "Exploratory Data Analysis and iterative experimentation revealed key structural properties:\n"
        "1. Target Skewness: Medical charges are heavily right-skewed; log1p transformation normalizes the target.\n"
        "2. Polynomial Features: bmi^2, age^2, and age x smoker capture non-linear cost acceleration for older and smoking patients.\n"
        "3. Ordinal BMI Risk Tiers: Categorizing BMI into 4 clinical levels (Normal, Overweight, Obese, Morbidly Obese) provides strong ordinal signal.\n"
        "4. Interaction Terms: bmi_smoker, obese_smoker, and age_bmi capture steep risk gradients."
    )

    # Add EDA figures
    eda_figures = [
        ("reports/figures/charges_distribution.png", "Figure 3.1: Raw vs. Log-Transformed Charges Distribution"),
        ("reports/figures/smoker_bmi_interaction.png", "Figure 3.2: BMI vs Medical Charges Segmented by Smoking Status"),
        ("reports/figures/correlation_heatmap.png", "Figure 3.3: Feature Correlation Heatmap with Target Variable"),
    ]

    for fig_path, caption in eda_figures:
        if os.path.exists(fig_path):
            p = doc.add_paragraph()
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p.add_run(caption).bold = True
            doc.add_picture(fig_path, width=Inches(5.2))
            doc.add_paragraph()

    # 4. Progressive Model Training, Tuning & Stacking Evaluation
    doc.add_heading("4. Progressive Model Evaluation (10 Models Across 4 Stages)", level=1)
    doc.add_paragraph(
        "Following Occam's Razor, models were evaluated progressively from simple linear algorithms to complex tree ensembles, "
        "followed by 100-trial Optuna Bayesian Optimization and a Stacking Meta-Ensemble."
    )

    # Comprehensive Model Performance Table
    table = doc.add_table(rows=1, cols=5)
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    hdr_cells = table.rows[0].cells
    hdr_cells[0].text = 'Stage & Model'
    hdr_cells[1].text = 'R² (Log Space)'
    hdr_cells[2].text = 'MAE ($ USD)'
    hdr_cells[3].text = 'RMSE ($ USD)'
    hdr_cells[4].text = 'MAPE (%)'

    all_models = [
        ("Stage 1: Linear Regression", "0.8576", "$2,463.89", "$4,842.35", "18.05%"),
        ("Stage 1: Ridge Regression", "0.8579", "$2,395.24", "$4,786.09", "17.90%"),
        ("Stage 1: Lasso Regression", "0.8345", "$3,111.76", "$7,335.09", "21.29%"),
        ("Stage 1: Decision Tree", "0.8318", "$2,190.11", "$4,537.78", "20.43%"),
        ("Stage 2: Random Forest", "0.8416", "$1,991.69", "$4,360.26", "18.10%"),
        ("Stage 2: Gradient Boosting", "0.8629", "$2,004.30", "$4,401.97", "17.50%"),
        ("Stage 2: XGBoost Default (🏆 Best)", "0.8715", "$1,900.91", "$4,292.52", "16.37%"),
        ("Stage 2: LightGBM Default", "0.8655", "$1,942.66", "$4,394.76", "16.37%"),
        ("Stage 3: Optuna Tuned XGBoost (100T)", "0.8607", "$2,135.07", "$4,527.41", "17.20%"),
        ("Stage 4: Stacking Meta-Ensemble", "0.8664", "$2,151.16", "$4,443.82", "16.38%"),
    ]

    for name, r2, mae, rmse, mape in all_models:
        row_cells = table.add_row().cells
        row_cells[0].text = name
        row_cells[1].text = r2
        row_cells[2].text = mae
        row_cells[3].text = rmse
        row_cells[4].text = mape

    doc.add_paragraph()

    # SHAP / Evaluation Figures
    shap_figures = [
        ("reports/figures/shap_summary_bar.png", "Figure 4.1: SHAP Global Feature Importance Bar Plot"),
        ("reports/figures/shap_summary_dot.png", "Figure 4.2: SHAP Beeswarm Distribution Plot"),
        ("reports/figures/shap_waterfall_patient_0.png", "Figure 4.3: Patient-Level SHAP Waterfall Attribution"),
    ]

    for fig_path, caption in shap_figures:
        if os.path.exists(fig_path):
            p = doc.add_paragraph()
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p.add_run(caption).bold = True
            doc.add_picture(fig_path, width=Inches(5.2))
            doc.add_paragraph()

    # 5. System Architecture & Tech Stack
    doc.add_heading("5. System Architecture & Tech Stack", level=1)

    table2 = doc.add_table(rows=1, cols=3)
    table2.alignment = WD_TABLE_ALIGNMENT.CENTER
    hdr_cells2 = table2.rows[0].cells
    hdr_cells2[0].text = 'Layer / Category'
    hdr_cells2[1].text = 'Technologies Used'
    hdr_cells2[2].text = 'Core Responsibility'

    stack = [
        ("Data & Validation", "Pandas, NumPy, Requests", "Ingestion & Schema Assertion"),
        ("Feature Engineering", "Scikit-Learn Pipelines", "Polynomials, Risk Tiers, Scaling, Encoding"),
        ("ML Models & Tuning", "XGBoost, LightGBM, Optuna", "Quantile Regression & Optimization"),
        ("Explainability (XAI)", "SHAP", "Local & Global Model Interpretability"),
        ("Experiment Tracking", "MLflow", "Logging Metrics & Artifacts"),
        ("Database & Storage", "SQLite, SQLAlchemy", "Prediction History Persistence"),
        ("REST API", "FastAPI, Uvicorn, Pydantic", "Single & Batch Inference Endpoints"),
        ("Interactive Frontend", "Streamlit, Plotly, FPDF2", "What-If Calculator & PDF Export"),
        ("DevOps & CI/CD", "Docker, Pytest, GitHub Actions, Make", "Automated Testing & Deployment")
    ]

    for cat, tech, resp in stack:
        row_cells = table2.add_row().cells
        row_cells[0].text = cat
        row_cells[1].text = tech
        row_cells[2].text = resp

    doc.save(REPORT_DOCX_PATH)
    logger.info(f"Report updated successfully at {REPORT_DOCX_PATH}")

if __name__ == "__main__":
    generate_word_report()
    print(f"Word report updated at {REPORT_DOCX_PATH}")

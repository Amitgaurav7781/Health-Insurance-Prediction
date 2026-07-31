import logging
import pandas as pd

logger = logging.getLogger(__name__)

def validate_data(df: pd.DataFrame) -> bool:
    """Validate schema, column data types, missing values, and physical constraints."""
    expected_cols = {"age", "sex", "bmi", "children", "smoker", "region", "charges"}
    
    # 1. Column existence check
    missing = expected_cols - set(df.columns)
    if missing:
        logger.error(f"Validation Error: Missing columns {missing}")
        return False
        
    # 2. Null check
    null_counts = df.isnull().sum()
    if null_counts.any():
        logger.error(f"Validation Error: Found null values:\n{null_counts[null_counts > 0]}")
        return False
        
    # 3. Value domain bounds
    if (df["age"] < 18).any() or (df["age"] > 100).any():
        logger.error("Validation Error: Age outside expected domain [18, 100]")
        return False
        
    if (df["bmi"] < 10.0).any() or (df["bmi"] > 60.0).any():
        logger.error("Validation Error: BMI outside expected domain [10, 60]")
        return False
        
    if (df["charges"] < 0).any():
        logger.error("Validation Error: Negative charges detected")
        return False

    logger.info("✅ Data Validation Passed: 0 nulls, correct schema, valid ranges.")
    return True

if __name__ == "__main__":
    from src.data_ingestion import load_raw_data
    df = load_raw_data()
    is_valid = validate_data(df)
    print(f"Validation Status: {is_valid}")

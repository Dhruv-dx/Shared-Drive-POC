"""
processor.py — Load and process an Excel file from in-memory bytes.

Extend the process() / summarize() methods with your own business logic.
"""

import io
import logging
from typing import Optional, Union

import pandas as pd

log = logging.getLogger(__name__)


class ExcelProcessor:
    """
    Loads an Excel file from raw bytes and exposes helpers for processing.

    Parameters
    ----------
    file_bytes : bytes
        Raw content of the .xlsx / .xls file.
    file_name : str
        Original filename (used for logging and format detection).

    Example
    -------
    processor = ExcelProcessor(file_bytes=content, file_name="report.xlsx")
    df = processor.load(sheet_name="Sales")
    summary = processor.summarize(df)
    """

    def __init__(self, file_bytes: bytes, file_name: str = "workbook.xlsx"):
        self.file_bytes = file_bytes
        self.file_name = file_name

    # ─────────────────────────────────────────────────────────────────────
    # Loading
    # ─────────────────────────────────────────────────────────────────────

    def sheet_names(self) -> list[str]:
        """Return a list of all sheet names in the workbook."""
        xf = pd.ExcelFile(io.BytesIO(self.file_bytes))
        return xf.sheet_names

    def load(
        self,
        sheet_name: Optional[Union[str, int]] = 0,
        header_row: int = 0,
        skip_rows: Optional[int] = None,
        dtype: Optional[dict] = None,
    ) -> pd.DataFrame:
        """
        Load a sheet into a DataFrame.

        Parameters
        ----------
        sheet_name : str | int | None
            Sheet name or 0-based index. None loads all sheets as a dict.
        header_row : int
            Row number to use as column headers (0-indexed).
        skip_rows : int | None
            Number of rows to skip before reading data.
        dtype : dict | None
            Force column dtypes, e.g. {"date": str, "amount": float}.

        Returns
        -------
        pd.DataFrame
        """
        log.info(
            f"Loading '{self.file_name}' — sheet: "
            f"{'first sheet' if sheet_name == 0 else sheet_name}"
        )

        try:
            df = pd.read_excel(
                io.BytesIO(self.file_bytes),
                sheet_name=sheet_name,
                header=header_row,
                skiprows=skip_rows,
                dtype=dtype,
                engine=self._engine(),
            )
        except Exception as exc:
            raise ExcelProcessingError(
                f"Failed to load '{self.file_name}': {exc}"
            ) from exc

        df = self._clean(df)
        log.info(f"Loaded {len(df):,} rows × {len(df.columns)} columns.")
        return df

    def load_all_sheets(self) -> dict[str, pd.DataFrame]:
        """Load every sheet into a dict keyed by sheet name."""
        names = self.sheet_names()
        return {name: self.load(sheet_name=name) for name in names}

    # ─────────────────────────────────────────────────────────────────────
    # Processing hooks — extend these for your business logic
    # ─────────────────────────────────────────────────────────────────────

    def process(self, df: pd.DataFrame) -> pd.DataFrame:
        """
        Override or extend this method with your own transformation logic.

        Default: returns df unchanged.
        """
        return df

    def summarize(self, df: pd.DataFrame) -> pd.DataFrame:
        """
        Return a quick statistical summary of numeric columns.

        Returns a DataFrame with count / mean / min / max for each
        numeric column, plus non-null counts for all columns.
        """
        summary_rows = []

        for col in df.columns:
            row: dict = {"column": col, "dtype": str(df[col].dtype)}
            row["non_null"] = int(df[col].notna().sum())
            row["null"] = int(df[col].isna().sum())

            if pd.api.types.is_numeric_dtype(df[col]):
                row["min"] = df[col].min()
                row["max"] = df[col].max()
                row["mean"] = round(df[col].mean(), 4)
                row["sum"] = df[col].sum()
            else:
                row["unique_values"] = df[col].nunique()
                row["most_common"] = (
                    df[col].value_counts().idxmax()
                    if row["non_null"] > 0
                    else None
                )

            summary_rows.append(row)

        return pd.DataFrame(summary_rows).set_index("column")

    def validate(self, df: pd.DataFrame, required_columns: list[str]) -> bool:
        """
        Check that all required columns are present.

        Raises ExcelProcessingError if any are missing.
        """
        missing = [c for c in required_columns if c not in df.columns]
        if missing:
            raise ExcelProcessingError(
                f"Missing required columns: {missing}. "
                f"Available: {list(df.columns)}"
            )
        log.info("Column validation passed.")
        return True

    # ─────────────────────────────────────────────────────────────────────
    # Helpers
    # ─────────────────────────────────────────────────────────────────────

    def _engine(self) -> str:
        """Pick the right openpyxl / xlrd engine based on file extension."""
        name = self.file_name.lower()
        if name.endswith(".xls"):
            return "xlrd"
        return "openpyxl"  # handles .xlsx, .xlsm, .xlsb

    @staticmethod
    def _clean(df: pd.DataFrame) -> pd.DataFrame:
        """Strip whitespace from column names and string values."""
        df.columns = [
            str(c).strip() if isinstance(c, str) else c for c in df.columns
        ]
        # Strip strings in object columns
        str_cols = df.select_dtypes(include="object").columns
        for col in str_cols:
            df[col] = df[col].apply(
                lambda x: x.strip() if isinstance(x, str) else x
            )
        return df


class ExcelProcessingError(Exception):
    """Raised when Excel loading or processing fails."""

# app/utils/excel_utils.py
import pandas as pd
from typing import Dict, Any, Optional
from app.models.schemas import TableData

class ExcelDataProcessor:
    """Утиліти для обробки Excel даних"""
    
    @staticmethod
    def table_to_dataframe(table_data: TableData) -> Optional[pd.DataFrame]:
        """Конвертація TableData в pandas DataFrame"""
        try:
            if not table_data.headers or not table_data.rows:
                return None
            
            df = pd.DataFrame(table_data.rows, columns=table_data.headers)
            return df
        except Exception as e:
            print(f"Error converting to DataFrame: {e}")
            return None
    
    @staticmethod
    def format_table_context(table_data: TableData, max_rows: int = 10) -> str:
        """Форматування таблиці для LLM контексту (делегує до TableContextBuilder)."""
        from app.services.table_context import TableContextBuilder
        ctx = TableContextBuilder.build(table_data)
        return ctx if ctx else "Таблиця порожня або не надана."
    
    @staticmethod
    def get_table_statistics(table_data: TableData) -> Dict[str, Any]:
        """Отримання статистики таблиці"""
        df = ExcelDataProcessor.table_to_dataframe(table_data)
        
        if df is None or df.empty:
            return {}
        
        stats = {
            'total_rows': len(df),
            'total_columns': len(df.columns),
            'columns': list(df.columns),
            'numeric_columns': list(df.select_dtypes(include=['int64', 'float64']).columns),
            'text_columns': list(df.select_dtypes(include=['object']).columns),
            'missing_values': df.isnull().sum().to_dict(),
        }
        
        # Додаткова статистика для числових колонок
        numeric_stats = {}
        for col in stats['numeric_columns']:
            numeric_stats[col] = {
                'min': float(df[col].min()),
                'max': float(df[col].max()),
                'mean': float(df[col].mean()),
                'median': float(df[col].median()),
                'sum': float(df[col].sum()),
            }
        
        stats['numeric_statistics'] = numeric_stats
        
        return stats
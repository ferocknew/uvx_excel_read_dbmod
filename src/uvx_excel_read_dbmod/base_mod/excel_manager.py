"""
Excel 文件管理器 - 支持 pandas 和 polars 两种数据处理方式
"""
import pandas as pd
import polars as pl
from pathlib import Path
from typing import Optional, Literal, Union, List
from datetime import datetime


class ExcelManager:
    """Excel 文件管理器，提供统一的访问接口"""

    def __init__(
        self,
        file_path: str,
        engine: Literal["pandas", "polars"] = "pandas",
        header_row: int = 0
    ):
        """
        初始化 Excel 管理器

        Args:
            file_path: Excel 文件路径
            engine: 数据处理引擎，支持 "pandas" 或 "polars"
            header_row: 表头所在的行号（从 0 开始），默认 0
        """
        self.file_path = Path(file_path)
        if not self.file_path.exists():
            raise FileNotFoundError(f"文件不存在: {file_path}")

        self.engine = engine
        self.header_row = header_row
        self._sheet_names: Optional[list[str]] = None

    def get_sheet_names(self) -> list[str]:
        """获取所有 sheet 名称"""
        if self._sheet_names is None:
            if self.engine == "pandas":
                self._sheet_names = pd.ExcelFile(self.file_path).sheet_names
            else:
                self._sheet_names = self._get_sheet_names_polars()
        return self._sheet_names

    def _get_sheet_names_polars(self) -> list[str]:
        """使用 polars 获取 sheet 名称"""
        # polars 需要使用 openpyxl 来获取 sheet 名称
        import openpyxl
        wb = openpyxl.load_workbook(self.file_path, read_only=True)
        return wb.sheetnames

    def _parse_date_fields_pandas(self, df: pd.DataFrame, date_fields: list[str]) -> pd.DataFrame:
        """
        将指定字段转换为日期类型

        Args:
            df: pandas DataFrame
            date_fields: 需要转换为日期的字段列表

        Returns:
            转换后的 DataFrame
        """
        if not date_fields:
            return df

        for field in date_fields:
            if field in df.columns:
                # 尝试多种日期格式
                df[field] = pd.to_datetime(df[field], errors="coerce")

        return df

    def _parse_date_fields_polars(self, df: pl.DataFrame, date_fields: list[str]) -> pl.DataFrame:
        """
        将指定字段转换为日期类型

        Args:
            df: polars DataFrame
            date_fields: 需要转换为日期的字段列表

        Returns:
            转换后的 DataFrame
        """
        if not date_fields:
            return df

        for field in date_fields:
            if field in df.columns:
                # polars 使用 try_strftime 转换
                df = df.with_columns(
                    pl.col(field).str.strptime(pl.Date, "%Y-%m-%d", strict=False)
                        .fill_null(
                            pl.col(field).str.strptime(pl.Date, "%Y/%m/%d", strict=False)
                        )
                        .fill_null(
                            pl.col(field).str.strptime(pl.Date, "%Y-%m-%d %H:%M:%S", strict=False)
                        )
                        .fill_null(
                            pl.col(field).str.strptime(pl.Date, "%Y/%m/%d %H:%M:%S", strict=False)
                        )
                        .alias(field)
                )

        return df

    def get_sheet_title(self, sheet_name: str) -> list[str]:
        """
        获取 sheet 的表头（字段名）

        Args:
            sheet_name: sheet 名称

        Returns:
            表头列表
        """
        if self.engine == "pandas":
            return self._get_title_pandas(sheet_name)
        else:
            return self._get_title_polars(sheet_name)

    def _get_title_pandas(self, sheet_name: str) -> list[str]:
        df = pd.read_excel(self.file_path, sheet_name=sheet_name, header=self.header_row, nrows=0)
        return df.columns.tolist()

    def _get_title_polars(self, sheet_name: str) -> list[str]:
        # Polars 需要特殊处理：先读取表头行
        if self.header_row > 0:
            # 读取包含表头行的数据，然后提取列名
            df = pl.read_excel(self.file_path, sheet_name=sheet_name, read_options={"skip_rows": self.header_row})
            return df.columns
        else:
            df = pl.read_excel(self.file_path, sheet_name=sheet_name)
            return df.columns

    def get_row_count(self, sheet_name: str) -> int:
        """
        获取 sheet 的行数

        Args:
            sheet_name: sheet 名称

        Returns:
            行数
        """
        if self.engine == "pandas":
            df = pd.read_excel(self.file_path, sheet_name=sheet_name, header=self.header_row, usecols=[0])
            return len(df)
        else:
            # Polars 使用 read_options 来跳过行
            if self.header_row > 0:
                df = pl.read_excel(self.file_path, sheet_name=sheet_name, read_options={"skip_rows": self.header_row})
            else:
                df = pl.read_excel(self.file_path, sheet_name=sheet_name)
            return len(df)

    def get_row_by_id(self, sheet_name: str, row_id: int) -> dict:
        """
        根据 ID（行号）获取数据

        Args:
            sheet_name: sheet 名称
            row_id: 行号（从 1 开始，0 为表头）

        Returns:
            行数据字典 {字段名: 值}
        """
        if row_id < 1:
            raise ValueError("行号必须从 1 开始")

        if self.engine == "pandas":
            return self._get_row_by_id_pandas(sheet_name, row_id)
        else:
            return self._get_row_by_id_polars(sheet_name, row_id)

    def _get_row_by_id_pandas(self, sheet_name: str, row_id: int) -> dict:
        df = pd.read_excel(self.file_path, sheet_name=sheet_name, header=self.header_row)
        if row_id > len(df):
            raise ValueError(f"行号 {row_id} 超出范围，总行数: {len(df)}")
        row = df.iloc[row_id - 1]
        return {col: row[col] for col in df.columns}

    def _get_row_by_id_polars(self, sheet_name: str, row_id: int) -> dict:
        # Polars 使用 read_options 来跳过行
        if self.header_row > 0:
            df = pl.read_excel(self.file_path, sheet_name=sheet_name, read_options={"skip_rows": self.header_row})
        else:
            df = pl.read_excel(self.file_path, sheet_name=sheet_name)
        if row_id > len(df):
            raise ValueError(f"行号 {row_id} 超出范围，总行数: {len(df)}")
        row = df.row(row_id - 1)
        return dict(zip(df.columns, row))

    def query_by_conditions(
        self,
        sheet_name: str,
        conditions: list[dict],
        match_type: Literal["exact", "contains", "regex", "gt", "lt", "gte", "lte", "in", "not_in"] = "exact",
        date_fields: list[str] = None
    ) -> list[dict]:
        """
        根据多个条件查询数据

        Args:
            sheet_name: sheet 名称
            conditions: 条件列表，每个条件包含 field（字段名）和 value（值）
            match_type: 匹配类型
                - exact: 完全匹配
                - contains: 包含
                - regex: 正则匹配
                - gt: 大于
                - lt: 小于
                - gte: 大于等于
                - lte: 小于等于
                - in: 在列表中
                - not_in: 不在列表中
            date_fields: 需要解析为日期的字段列表

        Returns:
            匹配的行数据列表
        """
        if date_fields is None:
            date_fields = []

        if self.engine == "pandas":
            return self._query_by_conditions_pandas(sheet_name, conditions, match_type, date_fields)
        else:
            return self._query_by_conditions_polars(sheet_name, conditions, match_type, date_fields)

    def _query_by_conditions_pandas(
        self,
        sheet_name: str,
        conditions: list[dict],
        match_type: str,
        date_fields: list[str] = None
    ) -> list[dict]:
        df = pd.read_excel(self.file_path, sheet_name=sheet_name, header=self.header_row)

        # 处理日期字段
        if date_fields:
            df = self._parse_date_fields_pandas(df, date_fields)

        mask = pd.Series([True] * len(df))

        for condition in conditions:
            field = condition.get("field")
            value = condition.get("value")

            if field not in df.columns:
                raise ValueError(f"字段 '{field}' 不存在")

            if match_type == "exact":
                mask &= (df[field] == value)
            elif match_type == "contains":
                mask &= df[field].astype(str).str.contains(str(value), na=False)
            elif match_type == "regex":
                mask &= df[field].astype(str).str.match(str(value), na=False)
            elif match_type == "gt":
                mask &= (df[field] > value)
            elif match_type == "lt":
                mask &= (df[field] < value)
            elif match_type == "gte":
                mask &= (df[field] >= value)
            elif match_type == "lte":
                mask &= (df[field] <= value)
            elif match_type == "in":
                mask &= df[field].isin(value)
            elif match_type == "not_in":
                mask &= ~df[field].isin(value)

        result_df = df[mask]
        return result_df.to_dict(orient="records")

    def _query_by_conditions_polars(
        self,
        sheet_name: str,
        conditions: list[dict],
        match_type: str,
        date_fields: list[str] = None
    ) -> list[dict]:
        # Polars 使用 read_options 来跳过行
        if self.header_row > 0:
            df = pl.read_excel(self.file_path, sheet_name=sheet_name, read_options={"skip_rows": self.header_row})
        else:
            df = pl.read_excel(self.file_path, sheet_name=sheet_name)

        # 处理日期字段
        if date_fields:
            df = self._parse_date_fields_polars(df, date_fields)

        for condition in conditions:
            field = condition.get("field")
            value = condition.get("value")

            if field not in df.columns:
                raise ValueError(f"字段 '{field}' 不存在")

            if match_type == "exact":
                df = df.filter(pl.col(field) == value)
            elif match_type == "contains":
                df = df.filter(pl.col(field).cast(pl.Utf8).str.contains(str(value)))
            elif match_type == "regex":
                df = df.filter(pl.col(field).cast(pl.Utf8).str.contains(str(value)))
            elif match_type == "gt":
                df = df.filter(pl.col(field) > value)
            elif match_type == "lt":
                df = df.filter(pl.col(field) < value)
            elif match_type == "gte":
                df = df.filter(pl.col(field) >= value)
            elif match_type == "lte":
                df = df.filter(pl.col(field) <= value)
            elif match_type == "in":
                df = df.filter(pl.col(field).is_in(value))
            elif match_type == "not_in":
                df = df.filter(~pl.col(field).is_in(value))

        return df.to_dicts()

    def group_by_title(
        self,
        sheet_name: str,
        title: str,
        count_only: bool = False
    ) -> Union[dict, list[dict]]:
        """
        按表头分组统计

        Args:
            sheet_name: sheet 名称
            title: 表头（字段）名
            count_only: 是否只返回计数

        Returns:
            如果 count_only=True，返回 {值: 计数}
            否则返回 [{值: xxx, count: xxx}, ...]
        """
        if self.engine == "pandas":
            return self._group_by_title_pandas(sheet_name, title, count_only)
        else:
            return self._group_by_title_polars(sheet_name, title, count_only)

    def _group_by_title_pandas(
        self,
        sheet_name: str,
        title: str,
        count_only: bool
    ) -> Union[dict, list[dict]]:
        df = pd.read_excel(self.file_path, sheet_name=sheet_name, header=self.header_row)

        if title not in df.columns:
            raise ValueError(f"字段 '{title}' 不存在")

        grouped = df.groupby(title).size().sort_values(ascending=False)

        if count_only:
            return grouped.to_dict()
        else:
            return [
                {"value": val, "count": count}
                for val, count in grouped.items()
            ]

    def _group_by_title_polars(
        self,
        sheet_name: str,
        title: str,
        count_only: bool
    ) -> Union[dict, list[dict]]:
        # Polars 使用 read_options 来跳过行
        if self.header_row > 0:
            df = pl.read_excel(self.file_path, sheet_name=sheet_name, read_options={"skip_rows": self.header_row})
        else:
            df = pl.read_excel(self.file_path, sheet_name=sheet_name)

        if title not in df.columns:
            raise ValueError(f"字段 '{title}' 不存在")

        grouped = df.groupby(title).agg(pl.len()).sort("len", descending=True)

        if count_only:
            result = grouped.to_dicts()
            return {row[title]: row["len"] for row in result}
        else:
            return [
                {"value": row[title], "count": row["len"]}
                for row in grouped.to_dicts()
            ]

    def search_keyword(
        self,
        sheet_name: str,
        keyword: str,
        case_sensitive: bool = False
    ) -> list[dict]:
        """
        在 sheet 中搜索关键字

        Args:
            sheet_name: sheet 名称
            keyword: 搜索关键字
            case_sensitive: 是否区分大小写

        Returns:
            包含关键字的行数据列表（附带行号信息）
        """
        if self.engine == "pandas":
            return self._search_keyword_pandas(sheet_name, keyword, case_sensitive)
        else:
            return self._search_keyword_polars(sheet_name, keyword, case_sensitive)

    def _search_keyword_pandas(
        self,
        sheet_name: str,
        keyword: str,
        case_sensitive: bool
    ) -> list[dict]:
        df = pd.read_excel(self.file_path, sheet_name=sheet_name, header=self.header_row)

        mask = pd.Series([False] * len(df))
        for col in df.columns:
            if case_sensitive:
                mask |= df[col].astype(str).str.contains(keyword, na=False)
            else:
                mask |= df[col].astype(str).str.contains(keyword, case=False, na=False)

        result_df = df[mask].reset_index(drop=True)
        result = []
        for idx, row in result_df.iterrows():
            row_dict = row.to_dict()
            row_dict["_row_id"] = idx + 1
            result.append(row_dict)
        return result

    def _search_keyword_polars(
        self,
        sheet_name: str,
        keyword: str,
        case_sensitive: bool
    ) -> list[dict]:
        # Polars 使用 read_options 来跳过行
        if self.header_row > 0:
            df = pl.read_excel(self.file_path, sheet_name=sheet_name, read_options={"skip_rows": self.header_row})
        else:
            df = pl.read_excel(self.file_path, sheet_name=sheet_name)

        if case_sensitive:
            pattern = keyword
        else:
            pattern = f"(?i){keyword}"

        result = df.filter(
            pl.any_horizontal(pl.col(pl.Utf8).str.contains(pattern))
        )

        return [{"_row_id": i + 1, **row} for i, row in enumerate(result.to_dicts())]

    def advanced_group_by(
        self,
        sheet_name: str,
        group_by_fields: list[str],
        aggregations: dict,
        offset: int = 0,
        limit: int = None,
        date_fields: list[str] = None
    ) -> dict:
        """
        高级分组统计 - 支持多字段分组和多种聚合函数

        Args:
            sheet_name: sheet 名称
            group_by_fields: 分组字段列表（支持多个字段）
            aggregations: 聚合配置字典，格式：{字段名: [聚合函数列表]}
                         聚合函数支持: count, sum, mean, min, max, median, std
            offset: 跳过前 N 条结果，用于分页，默认 0
            limit: 返回结果的最大数量，用于分页，默认 None（返回全部）
            date_fields: 需要解析为日期的字段列表

        Returns:
            {
                "sheet_name": str,
                "group_by_fields": list[str],
                "aggregations": dict,
                "result_count": int,
                "result": list[dict],
                "offset": int,
                "limit": int
            }
        """
        if date_fields is None:
            date_fields = []

        if self.engine == "pandas":
            return self._advanced_group_by_pandas(sheet_name, group_by_fields, aggregations, offset, limit, date_fields)
        else:
            return self._advanced_group_by_polars(sheet_name, group_by_fields, aggregations, offset, limit, date_fields)

    def _advanced_group_by_pandas(
        self,
        sheet_name: str,
        group_by_fields: list[str],
        aggregations: dict,
        offset: int = 0,
        limit: int = None,
        date_fields: list[str] = None
    ) -> dict:
        df = pd.read_excel(self.file_path, sheet_name=sheet_name, header=self.header_row)

        # 处理日期字段
        if date_fields:
            df = self._parse_date_fields_pandas(df, date_fields)

        # 验证分组字段
        for field in group_by_fields:
            if field not in df.columns:
                raise ValueError(f"分组字段 '{field}' 不存在")

        # 构建 agg 字典
        agg_dict = {}
        for field, funcs in aggregations.items():
            if field not in df.columns:
                raise ValueError(f"聚合字段 '{field}' 不存在")

            agg_funcs = []
            for func in funcs:
                if func == "count":
                    agg_funcs.append("count")
                elif func == "sum":
                    agg_funcs.append("sum")
                elif func == "mean":
                    agg_funcs.append("mean")
                elif func == "min":
                    agg_funcs.append("min")
                elif func == "max":
                    agg_funcs.append("max")
                elif func == "median":
                    agg_funcs.append("median")
                elif func == "std":
                    agg_funcs.append("std")
                else:
                    raise ValueError(f"不支持的聚合函数: {func}")

            agg_dict[field] = agg_funcs

        # 执行分组聚合
        if not agg_dict:
            # 如果没有聚合字段，只做分组计数
            grouped = df.groupby(group_by_fields).size().reset_index(name="count")
            result_data = grouped.to_dict(orient="records")
        else:
            grouped = df.groupby(group_by_fields).agg(agg_dict)
            # 展平多级列名
            grouped.columns = ["_".join(col).strip() for col in grouped.columns.values]
            result_data = grouped.reset_index().to_dict(orient="records")

        # 应用 offset 和 limit
        total_count = len(result_data)
        if offset > 0:
            result_data = result_data[offset:]
        if limit is not None:
            result_data = result_data[:limit]

        return {
            "sheet_name": sheet_name,
            "group_by_fields": group_by_fields,
            "aggregations": aggregations,
            "result_count": len(result_data),
            "total_count": total_count,
            "result": result_data,
            "offset": offset,
            "limit": limit
        }

    def _advanced_group_by_polars(
        self,
        sheet_name: str,
        group_by_fields: list[str],
        aggregations: dict,
        offset: int = 0,
        limit: int = None,
        date_fields: list[str] = None
    ) -> dict:
        # Polars 使用 read_options 来跳过行
        if self.header_row > 0:
            df = pl.read_excel(self.file_path, sheet_name=sheet_name, read_options={"skip_rows": self.header_row})
        else:
            df = pl.read_excel(self.file_path, sheet_name=sheet_name)

        # 处理日期字段
        if date_fields:
            df = self._parse_date_fields_polars(df, date_fields)

        # 验证分组字段
        for field in group_by_fields:
            if field not in df.columns:
                raise ValueError(f"分组字段 '{field}' 不存在")

        # 构建聚合表达式
        agg_exprs = []
        for field, funcs in aggregations.items():
            if field not in df.columns:
                raise ValueError(f"聚合字段 '{field}' 不存在")

            for func in funcs:
                if func == "count":
                    agg_exprs.append(pl.col(field).count().alias(f"{field}_count"))
                elif func == "sum":
                    agg_exprs.append(pl.col(field).sum().alias(f"{field}_sum"))
                elif func == "mean":
                    agg_exprs.append(pl.col(field).mean().alias(f"{field}_mean"))
                elif func == "min":
                    agg_exprs.append(pl.col(field).min().alias(f"{field}_min"))
                elif func == "max":
                    agg_exprs.append(pl.col(field).max().alias(f"{field}_max"))
                elif func == "median":
                    agg_exprs.append(pl.col(field).median().alias(f"{field}_median"))
                elif func == "std":
                    agg_exprs.append(pl.col(field).std().alias(f"{field}_std"))
                else:
                    raise ValueError(f"不支持的聚合函数: {func}")

        # 执行分组聚合
        if not agg_exprs:
            # 如果没有聚合字段，只做分组计数
            grouped = df.groupby(group_by_fields).agg(pl.len().alias("count"))
        else:
            grouped = df.groupby(group_by_fields).agg(agg_exprs)

        # 应用 offset 和 limit
        total_count = len(grouped)
        if offset > 0:
            grouped = grouped.slice(offset, len(grouped))
        if limit is not None:
            grouped = grouped.slice(0, limit)

        result_data = grouped.to_dicts()

        return {
            "sheet_name": sheet_name,
            "group_by_fields": group_by_fields,
            "aggregations": aggregations,
            "result_count": len(result_data),
            "total_count": total_count,
            "result": result_data,
            "offset": offset,
            "limit": limit
        }

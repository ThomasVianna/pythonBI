#!/usr/bin/env python3
# python_bi.py — "planilhas em Python" no estilo PythonBI.
# Foco: carregar CSVs, limpar dados, criar KPIs, pivôs, gráficos simples e exportar para Excel.
# Uso tradicional, sem firula moderna: pandas, matplotlib, xlsxwriter. Executa no terminal.
# ------------------------------------------------------------------------------

import os
import sys
import json
import math
import glob
import shutil
import textwrap
from dataclasses import dataclass, field
from typing import List, Dict, Optional, Any, Tuple
from datetime import datetime
import pandas as pd
import numpy as np

# matplotlib só quando precisar gerar gráfico em arquivo PNG.
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt

# ------------------------------------------------------------------------------
# Utilidades
# ------------------------------------------------------------------------------

def log(msg: str) -> None:
    print(f"[{datetime.now().strftime('%Y-%m-%d %H:%M:%S')}] {msg}")

def ensure_dir(path: str) -> None:
    os.makedirs(path, exist_ok=True)

def slugify(name: str) -> str:
    return "".join(c.lower() if c.isalnum() else "-" for c in name).strip("-")

def try_parse_date(s: Any) -> Any:
    if pd.isna(s):
        return s
    if isinstance(s, (datetime, np.datetime64)):
        return pd.to_datetime(s, errors="coerce")
    # Tentativa com formatos comuns
    for fmt in ("%Y-%m-%d", "%d/%m/%Y", "%d-%m-%Y", "%Y/%m/%d", "%d/%m/%y"):
        try:
            return datetime.strptime(str(s), fmt)
        except Exception:
            continue
    # Pandas como fallback
    return pd.to_datetime(s, errors="coerce")

def safe_num(x: Any) -> float:
    try:
        if isinstance(x, str):
            x = x.replace(",", ".")
        return float(x)
    except Exception:
        return np.nan

# ------------------------------------------------------------------------------
# Configuração de colunas e tipos
# ------------------------------------------------------------------------------

@dataclass
class ColumnSpec:
    name: str
    dtype: str = "auto"          # "auto", "str", "int", "float", "date", "bool"
    required: bool = False
    rename_from: List[str] = field(default_factory=list)

# ------------------------------------------------------------------------------
# DataModel: carrega e guarda tabelas nomeadas
# ------------------------------------------------------------------------------

@dataclass
class DataModel:
    tables: Dict[str, pd.DataFrame] = field(default_factory=dict)

    def add(self, name: str, df: pd.DataFrame) -> None:
        self.tables[name] = df

    def get(self, name: str) -> pd.DataFrame:
        if name not in self.tables:
            raise KeyError(f"Tabela '{name}' não encontrada.")
        return self.tables[name]

    def list_tables(self) -> List[str]:
        return list(self.tables.keys())

# ------------------------------------------------------------------------------
# Carregamento e limpeza
# ------------------------------------------------------------------------------

class Loader:
    def __init__(self, data_dir: str):
        self.data_dir = data_dir

    def load_csvs(self) -> DataModel:
        model = DataModel()
        files = glob.glob(os.path.join(self.data_dir, "*.csv"))
        if not files:
            log("Nenhum CSV encontrado.")
        for f in files:
            name = os.path.splitext(os.path.basename(f))[0]
            log(f"Carregando {f} -> {name}")
            df = pd.read_csv(f, encoding="utf-8", sep=",")
            df = self._standardize_columns(df)
            model.add(name, df)
        return model

    def _standardize_columns(self, df: pd.DataFrame) -> pd.DataFrame:
        df = df.copy()
        df.columns = [c.strip().lower().replace(" ", "_") for c in df.columns]
        return df

    def apply_specs(self, df: pd.DataFrame, specs: List[ColumnSpec]) -> pd.DataFrame:
        df = df.copy()
        # Renomear baseado em "rename_from"
        rename_map = {}
        for s in specs:
            for old in s.rename_from:
                if old in df.columns:
                    rename_map[old] = s.name
        if rename_map:
            df = df.rename(columns=rename_map)
        # Garantir colunas e tipos
        for s in specs:
            if s.name not in df.columns:
                if s.required:
                    raise ValueError(f"Coluna obrigatória ausente: {s.name}")
                df[s.name] = np.nan
            if s.dtype == "date":
                df[s.name] = df[s.name].apply(try_parse_date)
            elif s.dtype == "int":
                df[s.name] = pd.to_numeric(df[s.name], errors="coerce").astype("Int64")
            elif s.dtype == "float":
                df[s.name] = df[s.name].apply(safe_num)
            elif s.dtype == "bool":
                df[s.name] = df[s.name].astype("boolean")
            elif s.dtype == "str":
                df[s.name] = df[s.name].astype(str)
            else:
                # auto: deixa quieto
                pass
        return df

# ------------------------------------------------------------------------------
# Transformações padrão
# ------------------------------------------------------------------------------

class Transform:
    @staticmethod
    def add_total(df: pd.DataFrame, qty_col: str, price_col: str, total_col: str = "total") -> pd.DataFrame:
        df = df.copy()
        df[total_col] = pd.to_numeric(df[qty_col], errors="coerce") * pd.to_numeric(df[price_col], errors="coerce")
        return df

    @staticmethod
    def filter_by_period(df: pd.DataFrame, date_col: str, start: Optional[str] = None, end: Optional[str] = None) -> pd.DataFrame:
        df = df.copy()
        if start:
            start_dt = try_parse_date(start)
            df = df[df[date_col] >= start_dt]
        if end:
            end_dt = try_parse_date(end)
            df = df[df[date_col] <= end_dt]
        return df

    @staticmethod
    def join(left: pd.DataFrame, right: pd.DataFrame, on: List[str], how: str = "left") -> pd.DataFrame:
        return left.merge(right, on=on, how=how)

    @staticmethod
    def month_col(df: pd.DataFrame, date_col: str, out_col: str = "ano_mes") -> pd.DataFrame:
        df = df.copy()
        df[out_col] = pd.to_datetime(df[date_col], errors="coerce").dt.to_period("M").astype(str)
        return df

    @staticmethod
    def normalize_text(df: pd.DataFrame, cols: List[str]) -> pd.DataFrame:
        df = df.copy()
        for c in cols:
            if c in df.columns:
                df[c] = df[c].astype(str).str.strip().str.lower()
        return df

# ------------------------------------------------------------------------------
# KPIs e Pivôs
# ------------------------------------------------------------------------------

class Metrics:
    @staticmethod
    def kpis_vendas(df: pd.DataFrame, total_col: str = "total") -> Dict[str, Any]:
        total = pd.to_numeric(df[total_col], errors="coerce").sum()
        pedidos = len(df)
        ticket_medio = total / pedidos if pedidos else 0.0
        return {"faturamento_total": float(total), "num_pedidos": int(pedidos), "ticket_medio": float(ticket_medio)}

    @staticmethod
    def top_n(df: pd.DataFrame, group_col: str, total_col: str, n: int = 10) -> pd.DataFrame:
        g = df.groupby(group_col, dropna=False)[total_col].sum().reset_index()
        g = g.sort_values(total_col, ascending=False).head(n)
        return g

    @staticmethod
    def pivot(df: pd.DataFrame, index: List[str], columns: Optional[str], values: str, aggfunc: str = "sum") -> pd.DataFrame:
        pt = pd.pivot_table(df, index=index, columns=columns, values=values, aggfunc=aggfunc, fill_value=0, margins=True, margins_name="Total")
        pt = pt.reset_index()
        return pt

# ------------------------------------------------------------------------------
# Exportação para Excel e Gráficos
# ------------------------------------------------------------------------------

class Exporter:
    def __init__(self, out_dir: str):
        self.out_dir = out_dir
        ensure_dir(self.out_dir)

    def to_excel(self, model: DataModel, file_name: str, extras: Dict[str, Any]) -> str:
        path = os.path.join(self.out_dir, file_name)
        with pd.ExcelWriter(path, engine="xlsxwriter") as writer:
            # KPIs
            if "kpis" in extras:
                kpis_df = pd.DataFrame([extras["kpis"]])
                kpis_df.to_excel(writer, sheet_name="KPIs", index=False)
            # Top N
            if "top_clientes" in extras:
                extras["top_clientes"].to_excel(writer, sheet_name="Top_Clientes", index=False)
            if "pivot" in extras:
                extras["pivot"].to_excel(writer, sheet_name="Pivot", index=False)
            # Tabelas brutas
            for name, df in model.tables.items():
                df.to_excel(writer, sheet_name=f"Raw_{name[:25]}", index=False)
        log(f"Arquivo Excel gerado: {path}")
        return path

    def charts_to_png(self, df: pd.DataFrame, x: str, y: str, title: str, out_png: str) -> str:
        plt.figure(figsize=(10, 4))
        plt.title(title)
        plt.plot(df[x], df[y], marker="o")
        plt.xticks(rotation=45, ha="right")
        plt.tight_layout()
        plt.savefig(out_png, dpi=120)
        plt.close()
        log(f"Gráfico salvo: {out_png}")
        return out_png

# ------------------------------------------------------------------------------
# Pipeline pronto para uso
# ------------------------------------------------------------------------------

@dataclass
class PipelineConfig:
    data_dir: str
    out_dir: str = "out"
    vendas_file: str = "vendas.csv"
    clientes_file: str = "clientes.csv"

class Pipeline:
    def __init__(self, cfg: PipelineConfig):
        self.cfg = cfg
        self.loader = Loader(cfg.data_dir)
        self.exporter = Exporter(cfg.out_dir)
        self.model = DataModel()

    def run(self, start: Optional[str] = None, end: Optional[str] = None) -> Dict[str, Any]:
        model = self.loader.load_csvs()

        # Especificações de campos
        vendas_spec = [
            ColumnSpec("pedido_id", "str", True, ["id_pedido", "pedido"]),
            ColumnSpec("cliente_id", "str", True, ["id_cliente", "cliente"]),
            ColumnSpec("data_pedido", "date", True, ["data", "dt"]),
            ColumnSpec("produto", "str", False, ["item", "sku"]),
            ColumnSpec("quantidade", "float", True, ["qtd", "quant"]),
            ColumnSpec("preco_unit", "float", True, ["preco", "valor", "vl_unit"]),
            ColumnSpec("uf", "str", False, ["estado"]),
            ColumnSpec("canal", "str", False, ["origem", "canal_venda"]),
        ]

        clientes_spec = [
            ColumnSpec("cliente_id", "str", True, ["id", "codigo"]),
            ColumnSpec("nome", "str", True, ["cliente", "razao"]),
            ColumnSpec("segmento", "str", False, ["categoria"]),
            ColumnSpec("cidade", "str", False, []),
            ColumnSpec("uf", "str", False, []),
        ]

        vendas = model.get(os.path.splitext(self.cfg.vendas_file)[0])
        clientes = model.get(os.path.splitext(self.cfg.clientes_file)[0])

        vendas = self.loader.apply_specs(vendas, vendas_spec)
        clientes = self.loader.apply_specs(clientes, clientes_spec)

        vendas = Transform.normalize_text(vendas, ["uf", "canal", "produto"])
        clientes = Transform.normalize_text(clientes, ["segmento", "cidade", "uf"])

        vendas = Transform.add_total(vendas, "quantidade", "preco_unit", "total")

        if start or end:
            vendas = Transform.filter_by_period(vendas, "data_pedido", start, end)

        vendas = Transform.join(vendas, clientes[["cliente_id", "nome", "segmento", "cidade"]], on=["cliente_id"], how="left")

        vendas = Transform.month_col(vendas, "data_pedido", "ano_mes")

        kpis = Metrics.kpis_vendas(vendas, "total")

        top_clientes = Metrics.top_n(vendas, "nome", "total", 10)

        pivot = Metrics.pivot(vendas, ["ano_mes"], "uf", "total", "sum")

        self.model = DataModel({"vendas": vendas, "clientes": clientes})

        chart_dir = os.path.join(self.cfg.out_dir, "charts")
        ensure_dir(chart_dir)
        faturamento_mensal = vendas.groupby("ano_mes")["total"].sum().reset_index()
        chart_path = os.path.join(chart_dir, "faturamento_mensal.png")
        self.exporter.charts_to_png(faturamento_mensal, "ano_mes", "total", "Faturamento Mensal", chart_path)

        excel_path = self.exporter.to_excel(self.model, "relatorio.xlsx", {"kpis": kpis, "top_clientes": top_clientes, "pivot": pivot})

        return {"kpis": kpis, "top_clientes": top_clientes, "pivot": pivot, "excel": excel_path, "chart": chart_path}

# ------------------------------------------------------------------------------
# Interface de Linha de Comando
# ------------------------------------------------------------------------------

def parse_args(argv: List[str]) -> Dict[str, Any]:
    # Simples, sem dependência de argparse
    args = {"data_dir": "data", "out_dir": "out", "start": None, "end": None}
    for i, token in enumerate(argv):
        if token == "--data" and i + 1 < len(argv):
            args["data_dir"] = argv[i + 1]
        elif token == "--out" and i + 1 < len(argv):
            args["out_dir"] = argv[i + 1]
        elif token == "--start" and i + 1 < len(argv):
            args["start"] = argv[i + 1]
        elif token == "--end" and i + 1 < len(argv):
            args["end"] = argv[i + 1]
    return args

def main(argv: Optional[List[str]] = None) -> None:
    if argv is None:
        argv = sys.argv[1:]
    args = parse_args(argv)
    cfg = PipelineConfig(data_dir=args["data_dir"], out_dir=args["out_dir"])
    pipe = Pipeline(cfg)
    res = pipe.run(start=args["start"], end=args["end"])

if __name__ == "__main__":
    main()
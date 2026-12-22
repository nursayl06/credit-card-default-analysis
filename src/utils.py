"""Shared settings for all notebooks: paths, seed, column lists, plot style, small helpers."""
from pathlib import Path
import random

import numpy as np
import matplotlib.pyplot as plt
import seaborn as sns

# Paths: built from the project folder, so the code works on any computer
ROOT = Path(__file__).resolve().parents[1]
RAW_FILE = ROOT / 'data' / 'raw' / 'default of credit card clients.xls'
PROCESSED = ROOT / 'data' / 'processed'
CLEAN_FILE = PROCESSED / 'credit_clean.parquet'        # written by 02_clean
FEATURES_FILE = PROCESSED / 'credit_features.parquet'  # written by 03_transform_eda
REPORTS = ROOT / 'reports'
FIGURES = REPORTS / 'figures'
TABLES = REPORTS / 'tables'
for folder in (PROCESSED, FIGURES, TABLES):
    folder.mkdir(parents=True, exist_ok=True)

# One seed for the split, samples, bootstrap and models
SEED = 42
random.seed(SEED)
np.random.seed(SEED)

# Six months, September (1) back to April (6)
PAY_COLS = [f'PAY_{i}' for i in range(1, 7)]
BILL_COLS = [f'BILL_AMT{i}' for i in range(1, 7)]
AMT_COLS = [f'PAY_AMT{i}' for i in range(1, 7)]

# Plot style: gray = normal, orange = risk
GRAY, ORANGE, DARK = '#BDBDBD', '#eb6834', '#222222'
sns.set_theme(style='white')
plt.rcParams.update({'figure.dpi': 110, 'axes.spines.top': False, 'axes.spines.right': False})


def save(fig, name):
    """Save a figure to reports/figures and show it."""
    fig.tight_layout()
    fig.savefig(FIGURES / name, dpi=150, bbox_inches='tight')
    plt.show()


def fmt_p(p):
    """Write very small p-values as '< 0.001'."""
    return '< 0.001' if p < 0.001 else f'{p:.3f}'

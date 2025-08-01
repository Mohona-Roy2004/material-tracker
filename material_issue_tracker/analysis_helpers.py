import pandas as pd
from sklearn.cluster import KMeans

def get_summary_tables(df):
    """
    Returns:
        - material_summary: total quantity per material
        - dept_summary: number of issues per department
    """
    material_summary = df.groupby('Material Description')['Quantity'].sum().reset_index()
    dept_summary = df['Department'].value_counts().reset_index()
    dept_summary.columns = ['Department', 'Number of Issues']
    return material_summary, dept_summary


def get_top_materials(df, n=5):
    """
    Returns top n materials by total quantity.
    """
    top = df['Material Description'].value_counts().head(n).reset_index()
    top.columns = ['Material', 'Quantity']
    return top


def cluster_departments(df, n_clusters=3):
    """
    Groups departments into clusters based on total quantity issued.
    """
    dept_agg = df.groupby('Department')['Quantity'].sum().reset_index()
    if len(dept_agg) < n_clusters:
        n_clusters = len(dept_agg)
    if n_clusters == 0:
        dept_agg['Cluster'] = 0
    else:
        kmeans = KMeans(n_clusters=n_clusters, n_init=10)
        dept_agg['Cluster'] = kmeans.fit_predict(dept_agg[['Quantity']])
    return dept_agg

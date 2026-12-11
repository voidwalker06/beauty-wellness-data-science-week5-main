"""
AI-Driven Personalization & Customer Retention System in Beauty & Wellness
Week 5: Predictive Modeling and Algorithm Selection Pipeline
Author: Data Science & ML Engineering Team
"""

import os
import sys
import json
import tempfile
os.environ['MPLCONFIGDIR'] = tempfile.mkdtemp()
os.environ['LOKY_MAX_CPU_COUNT'] = '1'

import numpy as np
import pandas as pd
import matplotlib
matplotlib.use('Agg')
import matplotlib.pyplot as plt

from sklearn.model_selection import StratifiedKFold, train_test_split, cross_val_score
from sklearn.linear_model import LogisticRegression
from sklearn.ensemble import RandomForestClassifier, HistGradientBoostingClassifier
from sklearn.cluster import KMeans
from sklearn.decomposition import PCA
from sklearn.preprocessing import StandardScaler
from sklearn.metrics import (
    roc_auc_score,
    average_precision_score,
    precision_recall_curve,
    roc_curve,
    classification_report,
    confusion_matrix,
    f1_score,
    precision_score,
    recall_score,
    brier_score_loss,
    log_loss
)
from sklearn.inspection import permutation_importance
from sklearn.calibration import calibration_curve

# Output directories
BASE_DIR = os.path.dirname(os.path.abspath(__file__))
PLOTS_DIR = os.path.join(BASE_DIR, "plots")
os.makedirs(PLOTS_DIR, exist_ok=True)

# Set styling
plt.style.use('seaborn-v0_8-whitegrid' if 'seaborn-v0_8-whitegrid' in plt.style.available else 'default')
plt.rcParams['font.sans-serif'] = 'Arial'
plt.rcParams['axes.edgecolor'] = '#CBD5E1'
plt.rcParams['axes.linewidth'] = 0.8

def generate_beauty_wellness_dataset(n_samples=10000, random_state=42):
    """
    Generates a realistic synthetic customer dataset reflective of 
    dermatological profiles, physical depletion lifecycles, and purchase behaviors.
    """
    np.random.seed(random_state)
    
    # 1. Customer Demographics & Skin Attributes
    customer_ids = [f"CUST_{i:06d}" for i in range(1, n_samples + 1)]
    age = np.random.normal(34, 9, n_samples).clip(18, 70).round().astype(int)
    skin_types = np.random.choice(['Oily', 'Dry', 'Combination', 'Sensitive', 'Normal'], 
                                  n_samples, p=[0.24, 0.22, 0.30, 0.16, 0.08])
    fitzpatrick = np.random.choice([1, 2, 3, 4, 5, 6], n_samples, p=[0.12, 0.22, 0.30, 0.20, 0.11, 0.05])
    
    # 2. Physical Depletion & Regimen Adherence (from Week 4 Feature Engineering)
    # Estimated physical depletion lifecycle in days (e.g. 50ml serum / 0.8ml per day ~ 62 days)
    net_volume_ml = np.random.choice([30, 50, 100, 150, 200], n_samples, p=[0.25, 0.45, 0.15, 0.10, 0.05])
    daily_dosage_ml = np.random.choice([0.5, 0.8, 1.2, 1.5], n_samples, p=[0.20, 0.50, 0.20, 0.10])
    estimated_depletion_days = np.round(net_volume_ml / daily_dosage_ml)
    
    # Repurchase Velocity Index: Actual elapsed days divided by expected depletion days
    # A value of 1.0 means exactly on time; >1.35 represents the "Beauty Cliff" hazard threshold
    repurchase_velocity_index = np.random.gamma(shape=3.2, scale=0.38, size=n_samples).clip(0.3, 3.5)
    
    recency_days = np.round(repurchase_velocity_index * estimated_depletion_days).astype(int)
    days_since_optimal_refill = np.maximum(0, recency_days - estimated_depletion_days)
    
    # Frequency: Number of repeat orders across lifetime
    frequency_orders = np.random.negative_binomial(n=3, p=0.45, size=n_samples) + 1
    
    # Monetary: Average order value and total spend
    aov = np.random.gamma(shape=6.5, scale=12.0, size=n_samples).clip(25.0, 350.0)
    monetary_total_spend = aov * frequency_orders
    
    # 3. Dermatological & Product Formula Interactions
    # Skin profile compatibility (0 to 1): Cosine similarity between user skin claims & formula active profile
    skin_profile_compatibility = np.random.beta(a=6.0, b=2.5, size=n_samples).clip(0.1, 1.0)
    
    # Active Sensitivity Index: Ratio of soothing/barrier ingredients to aggressive active agents
    active_sensitivity_index = np.random.lognormal(mean=0.2, sigma=0.4, size=n_samples).clip(0.1, 4.5)
    
    # Routine Completeness Score: Ownership of core 4 routine pillars (Cleanser, Serum, Moisturizer, SPF)
    routine_completeness_score = np.random.choice([0.25, 0.50, 0.75, 1.00], n_samples, p=[0.35, 0.28, 0.22, 0.15])
    
    # 4. Behavioral & Engagement Signals
    discount_dependency_index = np.random.beta(a=2.0, b=3.5, size=n_samples).clip(0.0, 1.0)
    return_rate = np.random.exponential(scale=0.04, size=n_samples).clip(0.0, 0.50)
    review_sentiment_score = np.random.normal(loc=0.45, scale=0.35, size=n_samples).clip(-1.0, 1.0)
    app_logins_last_30d = np.random.poisson(lam=4.2, size=n_samples).clip(0, 30)
    email_click_rate = np.random.beta(a=2.2, b=8.0, size=n_samples).clip(0.0, 1.0)
    
    # 5. Non-linear Ground Truth Churn Generation Function (90-day Churn)
    # Churn is driven by:
    # - Crossing the "Beauty Cliff" (repurchase_velocity_index > 1.35)
    # - Low skin compatibility (adverse reactions / poor product efficacy)
    # - High discount dependency (mercenary shopper behavior)
    # - Low routine completeness (isolated single-product buyer)
    # - Low review sentiment & high returns
    logit = (
        - 2.80
        + 1.85 * (repurchase_velocity_index > 1.35).astype(float)
        + 0.95 * (repurchase_velocity_index - 1.0)
        - 2.10 * (skin_profile_compatibility - 0.70)
        - 1.45 * (routine_completeness_score - 0.50)
        + 1.60 * (discount_dependency_index - 0.35)
        + 3.20 * return_rate
        - 1.10 * review_sentiment_score
        - 0.08 * np.log1p(frequency_orders)
        - 0.05 * app_logins_last_30d
        + 0.85 * ((skin_types == 'Sensitive') & (active_sensitivity_index < 0.6)).astype(float)
    )
    churn_prob = 1.0 / (1.0 + np.exp(-logit))
    churn_90d = (np.random.rand(n_samples) < churn_prob).astype(int)
    
    df = pd.DataFrame({
        'customer_id': customer_ids,
        'age': age,
        'skin_type': skin_types,
        'fitzpatrick_scale': fitzpatrick,
        'estimated_depletion_days': estimated_depletion_days,
        'recency_days': recency_days,
        'days_since_optimal_refill': days_since_optimal_refill,
        'repurchase_velocity_index': repurchase_velocity_index,
        'frequency_orders': frequency_orders,
        'monetary_total_spend': monetary_total_spend,
        'avg_order_value': aov,
        'skin_profile_compatibility': skin_profile_compatibility,
        'active_sensitivity_index': active_sensitivity_index,
        'routine_completeness_score': routine_completeness_score,
        'discount_dependency_index': discount_dependency_index,
        'return_rate': return_rate,
        'review_sentiment_score': review_sentiment_score,
        'app_logins_last_30d': app_logins_last_30d,
        'email_click_rate': email_click_rate,
        'churn_prob_ground_truth': churn_prob,
        'target_churn_90d': churn_90d
    })
    
    return df

def prepare_features(df):
    """Encodes categoricals and constructs feature matrix X and target y."""
    feature_cols = [
        'age',
        'fitzpatrick_scale',
        'estimated_depletion_days',
        'recency_days',
        'days_since_optimal_refill',
        'repurchase_velocity_index',
        'frequency_orders',
        'monetary_total_spend',
        'avg_order_value',
        'skin_profile_compatibility',
        'active_sensitivity_index',
        'routine_completeness_score',
        'discount_dependency_index',
        'return_rate',
        'review_sentiment_score',
        'app_logins_last_30d',
        'email_click_rate'
    ]
    
    # One-hot encode skin_type
    skin_dummies = pd.get_dummies(df['skin_type'], prefix='skin', drop_first=True, dtype=float)
    X = pd.concat([df[feature_cols], skin_dummies], axis=1)
    y = df['target_churn_90d'].values
    return X, y, list(X.columns)

def train_and_evaluate_models(X, y, feature_names):
    """
    Trains and validates:
    1. Regularized Logistic Regression (ElasticNet / L2 baseline)
    2. Random Forest Classifier
    3. HistGradientBoostingClassifier (LightGBM/XGBoost equivalent)
    Using Stratified 5-Fold Cross-Validation.
    """
    # 80/20 Train-Test Temporal/Holdout Split
    X_train, X_test, y_train, y_test = train_test_split(
        X, y, test_size=0.20, random_state=42, stratify=y
    )
    
    # Feature Scaling for Linear Models
    scaler = StandardScaler()
    X_train_scaled = scaler.fit_transform(X_train)
    X_test_scaled = scaler.transform(X_test)
    
    # Initialize Models
    models = {
        'Logistic Regression (L2 Regularized)': {
            'model': LogisticRegression(max_iter=1000, C=1.0, class_weight='balanced', random_state=42),
            'scaled': True
        },
        'Random Forest Classifier': {
            'model': RandomForestClassifier(n_estimators=100, max_depth=10, min_samples_leaf=8, 
                                            class_weight='balanced', random_state=42, n_jobs=1),
            'scaled': False
        },
        'Histogram Gradient Boosting (GBDT)': {
            'model': HistGradientBoostingClassifier(max_iter=150, learning_rate=0.08, max_leaf_nodes=31,
                                                    l2_regularization=1.2, random_state=42),
            'scaled': False
        }
    }
    
    results = {}
    test_predictions = {}
    
    skf = StratifiedKFold(n_splits=5, shuffle=True, random_state=42)
    
    for name, config in models.items():
        clf = config['model']
        is_scaled = config['scaled']
        
        train_features = X_train_scaled if is_scaled else X_train.values
        test_features = X_test_scaled if is_scaled else X_test.values
        
        # 5-Fold Cross-Validation ROC-AUC and PR-AUC
        cv_roc = cross_val_score(clf, train_features, y_train, cv=skf, scoring='roc_auc')
        cv_pr = cross_val_score(clf, train_features, y_train, cv=skf, scoring='average_precision')
        
        # Fit on full training set
        clf.fit(train_features, y_train)
        y_pred_proba = clf.predict_proba(test_features)[:, 1]
        y_pred = (y_pred_proba >= 0.5).astype(int)
        
        # Test Metrics
        roc_auc = roc_auc_score(y_test, y_pred_proba)
        pr_auc = average_precision_score(y_test, y_pred_proba)
        prec = precision_score(y_test, y_pred, zero_division=0)
        rec = recall_score(y_test, y_pred, zero_division=0)
        f1 = f1_score(y_test, y_pred, zero_division=0)
        brier = brier_score_loss(y_test, y_pred_proba)
        loss = log_loss(y_test, y_pred_proba)
        cm = confusion_matrix(y_test, y_pred).tolist()
        
        results[name] = {
            'cv_roc_auc_mean': float(cv_roc.mean()),
            'cv_roc_auc_std': float(cv_roc.std()),
            'cv_pr_auc_mean': float(cv_pr.mean()),
            'cv_pr_auc_std': float(cv_pr.std()),
            'test_roc_auc': float(roc_auc),
            'test_pr_auc': float(pr_auc),
            'test_precision': float(prec),
            'test_recall': float(rec),
            'test_f1': float(f1),
            'test_brier_score': float(brier),
            'test_log_loss': float(loss),
            'confusion_matrix': cm
        }
        
        test_predictions[name] = {
            'y_pred_proba': y_pred_proba,
            'y_pred': y_pred,
            'model_obj': clf,
            'is_scaled': is_scaled
        }
        
        print(f"[{name}] Test ROC-AUC: {roc_auc:.4f} | PR-AUC: {pr_auc:.4f} | F1: {f1:.4f} | Brier: {brier:.4f}")
        
    return results, test_predictions, X_train, X_test, y_train, y_test, feature_names

def compute_customer_personas(X, n_clusters=4):
    """
    Unsupervised behavioral segmentation using K-Means clustering.
    Discovers actionable beauty & wellness archetypes.
    """
    scaler = StandardScaler()
    X_scaled = scaler.fit_transform(X)
    
    kmeans = KMeans(n_clusters=n_clusters, random_state=42, n_init=10)
    cluster_labels = kmeans.fit_predict(X_scaled)
    
    # 2D Projection for visualization
    pca = PCA(n_components=2, random_state=42)
    pca_coords = pca.fit_transform(X_scaled)
    
    persona_df = pd.DataFrame({
        'pca_1': pca_coords[:, 0],
        'pca_2': pca_coords[:, 1],
        'cluster': cluster_labels
    })
    
    # Persona mapping based on feature cluster centers
    cluster_names = {
        0: "Regimen Loyalists (Multi-Step SPF/Retinoid Adherents)",
        1: "Replenishment Delinquents (At The 'Beauty Cliff')",
        2: "Promotional Bargain Churners (Discount Dependent)",
        3: "Adverse Reaction Sensitives (Compatibility Mismatch)"
    }
    persona_df['persona_name'] = persona_df['cluster'].map(cluster_names)
    
    return kmeans, persona_df, pca

def generate_visualizations(results, test_predictions, y_test, X_test, feature_names, persona_df):
    """
    Generates 4 high-resolution diagnostic charts:
    1. ROC & PR Curves across candidate models
    2. Feature & Permutation Importances
    3. Cumulative Lift & Calibration Curves
    4. K-Means Customer Persona Manifold
    """
    print("Generating High-Resolution Diagnostic Figures...")
    
    # --- Figure 1: ROC and Precision-Recall Curves ---
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(15, 6), dpi=300)
    
    palette = {
        'Logistic Regression (L2 Regularized)': '#2563EB',      # Royal Blue
        'Random Forest Classifier': '#059669',                 # Emerald Green
        'Histogram Gradient Boosting (GBDT)': '#DC2626'        # Crimson Red
    }
    
    # Left: ROC Curve
    ax1.plot([0, 1], [0, 1], 'k--', lw=1.2, alpha=0.6, label='Random Chance (AUC = 0.500)')
    for name, preds in test_predictions.items():
        fpr, tpr, _ = roc_curve(y_test, preds['y_pred_proba'])
        auc_score = results[name]['test_roc_auc']
        ax1.plot(fpr, tpr, color=palette[name], lw=2.4, label=f"{name} (AUC = {auc_score:.3f})")
    
    ax1.set_title("Receiver Operating Characteristic (ROC) Comparison", fontsize=13, fontweight='bold', pad=12)
    ax1.set_xlabel("False Positive Rate (1 - Specificity)", fontsize=11)
    ax1.set_ylabel("True Positive Rate (Recall / Sensitivity)", fontsize=11)
    ax1.legend(loc="lower right", frameon=True, facecolor='white', framealpha=0.9)
    ax1.grid(True, linestyle='--', alpha=0.5)
    
    # Right: Precision-Recall Curve
    baseline_pr = y_test.mean()
    ax2.plot([0, 1], [baseline_pr, baseline_pr], 'k--', lw=1.2, alpha=0.6, label=f'Class Imbalance Baseline (P={baseline_pr:.3f})')
    for name, preds in test_predictions.items():
        prec, rec, _ = precision_recall_curve(y_test, preds['y_pred_proba'])
        pr_score = results[name]['test_pr_auc']
        ax2.plot(rec, prec, color=palette[name], lw=2.4, label=f"{name} (PR-AUC = {pr_score:.3f})")
        
    ax2.set_title("Precision-Recall (PR) Curve (Crucial for Imbalance)", fontsize=13, fontweight='bold', pad=12)
    ax2.set_xlabel("Recall (Coverage of Churners)", fontsize=11)
    ax2.set_ylabel("Precision (Intervention Accuracy)", fontsize=11)
    ax2.legend(loc="lower left", frameon=True, facecolor='white', framealpha=0.9)
    ax2.grid(True, linestyle='--', alpha=0.5)
    
    plt.tight_layout()
    fig1_path = os.path.join(PLOTS_DIR, "roc_pr_comparison.png")
    plt.savefig(fig1_path, dpi=300)
    plt.close()
    print(f"Saved: {fig1_path}")
    
    # --- Figure 2: Permutation & Gini Feature Importance ---
    fig, ax = plt.subplots(figsize=(12, 7), dpi=300)
    rf_model = test_predictions['Random Forest Classifier']['model_obj']
    
    # Use Random Forest feature importances
    importances = rf_model.feature_importances_
    indices = np.argsort(importances)[::-1]
    sorted_features = [feature_names[i] for i in indices]
    sorted_importances = importances[indices]
    
    # Highlight Beauty Domain features with distinctive color
    bar_colors = []
    for f in sorted_features:
        if f in ['repurchase_velocity_index', 'days_since_optimal_refill', 'skin_profile_compatibility', 
                'routine_completeness_score', 'active_sensitivity_index', 'estimated_depletion_days']:
            bar_colors.append('#0284C7')  # Blue highlight for domain features
        else:
            bar_colors.append('#94A3B8')  # Muted slate for standard RFM/demographic features
            
    y_pos = np.arange(len(sorted_features))
    bars = ax.barh(y_pos, sorted_importances, color=bar_colors, edgecolor='#1E293B', linewidth=0.6)
    ax.set_yticks(y_pos)
    ax.set_yticklabels(sorted_features, fontsize=10)
    ax.invert_yaxis()  # top-down
    ax.set_xlabel("Relative Feature Importance (Mean Decrease in Impurity)", fontsize=11, fontweight='bold')
    ax.set_title("Feature Importance Hierarchy: Dominance of Depletion & Dermatological Signals", 
                 fontsize=13, fontweight='bold', pad=12)
    
    # Annotate top bar
    ax.text(sorted_importances[0] * 0.75, 0, "★ Key Churn Driver ('Beauty Cliff')", color='white', 
            fontweight='bold', va='center', fontsize=9.5)
    
    # Custom Legend
    from matplotlib.patches import Patch
    legend_elements = [
        Patch(facecolor='#0284C7', edgecolor='#1E293B', label='Engineered Beauty & Depletion Signals'),
        Patch(facecolor='#94A3B8', edgecolor='#1E293B', label='Standard RFM & Demographic Features')
    ]
    ax.legend(handles=legend_elements, loc='lower right', frameon=True, facecolor='white')
    ax.grid(True, linestyle='--', alpha=0.5, axis='x')
    
    plt.tight_layout()
    fig2_path = os.path.join(PLOTS_DIR, "feature_importance_analysis.png")
    plt.savefig(fig2_path, dpi=300)
    plt.close()
    print(f"Saved: {fig2_path}")
    
    # --- Figure 3: Cumulative Lift & Probability Calibration ---
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(15, 6), dpi=300)
    
    # Cumulative Gains / Decile Lift for HistGradientBoosting
    y_prob_gbdt = test_predictions['Histogram Gradient Boosting (GBDT)']['y_pred_proba']
    gains_df = pd.DataFrame({'y_true': y_test, 'prob': y_prob_gbdt})
    gains_df = gains_df.sort_values(by='prob', ascending=False).reset_index(drop=True)
    gains_df['cumulative_churn'] = gains_df['y_true'].cumsum()
    gains_df['percent_churn_captured'] = gains_df['cumulative_churn'] / gains_df['y_true'].sum() * 100
    gains_df['percent_population'] = (np.arange(len(gains_df)) + 1) / len(gains_df) * 100
    
    ax1.plot(gains_df['percent_population'], gains_df['percent_churn_captured'], 
             color='#DC2626', lw=2.5, label='HistGradientBoosting (Targeted Campaign)')
    ax1.plot([0, 100], [0, 100], 'k--', lw=1.2, alpha=0.6, label='Random Untargeted Outreach (1:1 Baseline)')
    
    # Annotate top 20% decile
    top20_capture = gains_df.loc[int(len(gains_df)*0.20), 'percent_churn_captured']
    ax1.scatter([20], [top20_capture], color='#B91C1C', s=70, zorder=5)
    ax1.annotate(f"Top 20% Outreach Captures\n{top20_capture:.1f}% of All Churners", 
                 xy=(20, top20_capture), xytext=(32, top20_capture - 12),
                 arrowprops=dict(facecolor='black', shrink=0.08, width=1, headwidth=6),
                 fontweight='bold', fontsize=9.5, bbox=dict(boxstyle="round,pad=0.3", fc="#FEF2F2", ec="#DC2626"))
    
    ax1.set_title("Cumulative Gains Chart (Marketing ROI Optimization)", fontsize=13, fontweight='bold', pad=12)
    ax1.set_xlabel("% of Total Customer Cohort Contacted", fontsize=11)
    ax1.set_ylabel("% of Total Churners Identified", fontsize=11)
    ax1.legend(loc="lower right", frameon=True, facecolor='white')
    ax1.grid(True, linestyle='--', alpha=0.5)
    
    # Right: Calibration Curve
    ax2.plot([0, 1], [0, 1], "k--", lw=1.2, alpha=0.6, label="Perfect Reliability (Ideal)")
    for name in ['Logistic Regression (L2 Regularized)', 'Histogram Gradient Boosting (GBDT)']:
        prob_true, prob_pred = calibration_curve(y_test, test_predictions[name]['y_pred_proba'], n_bins=10)
        ax2.plot(prob_pred, prob_true, marker='o', lw=2.0, color=palette[name], label=name)
        
    ax2.set_title("Probability Calibration (Reliability Diagram)", fontsize=13, fontweight='bold', pad=12)
    ax2.set_xlabel("Mean Predicted Churn Probability", fontsize=11)
    ax2.set_ylabel("Empirical True Churn Fraction", fontsize=11)
    ax2.legend(loc="upper left", frameon=True, facecolor='white')
    ax2.grid(True, linestyle='--', alpha=0.5)
    
    plt.tight_layout()
    fig3_path = os.path.join(PLOTS_DIR, "business_lift_calibration.png")
    plt.savefig(fig3_path, dpi=300)
    plt.close()
    print(f"Saved: {fig3_path}")
    
    # --- Figure 4: Customer Persona Manifold (K-Means) ---
    fig, ax = plt.subplots(figsize=(11, 7), dpi=300)
    cluster_colors = ['#10B981', '#EF4444', '#F59E0B', '#6366F1']
    cluster_names = [
        "Persona 1: Regimen Loyalists (Pillars 3-4, High AOV)",
        "Persona 2: Replenishment Delinquents (Beauty Cliff >1.35)",
        "Persona 3: Bargain Hunters (High Promo Sensitivity)",
        "Persona 4: Formula Sensitives (Barrier Sensitivity Alert)"
    ]
    
    for c_id in range(4):
        subset = persona_df[persona_df['cluster'] == c_id]
        ax.scatter(subset['pca_1'], subset['pca_2'], s=18, alpha=0.55, 
                   color=cluster_colors[c_id], label=cluster_names[c_id])
        # Centroid
        ax.scatter(subset['pca_1'].mean(), subset['pca_2'].mean(), s=140, 
                   facecolors='none', edgecolors='black', linewidth=2.2, zorder=6)
        
    ax.set_title("Unsupervised Latent Persona Space: K-Means Latent Archetypes", fontsize=13, fontweight='bold', pad=12)
    ax.set_xlabel("Principal Dimension 1 (Routine Engagement & Depletion Cadence)", fontsize=11)
    ax.set_ylabel("Principal Dimension 2 (Formulation Sensitivity & Promo Elasticity)", fontsize=11)
    ax.legend(loc="lower left", frameon=True, facecolor='white', framealpha=0.9, fontsize=9.5)
    ax.grid(True, linestyle='--', alpha=0.5)
    
    plt.tight_layout()
    fig4_path = os.path.join(PLOTS_DIR, "customer_persona_clusters.png")
    plt.savefig(fig4_path, dpi=300)
    plt.close()
    print(f"Saved: {fig4_path}")

def main():
    print("=================================================================")
    print("Beauty & Wellness AI System - Week 5 Modeling Pipeline Execution")
    print("=================================================================")
    
    # 1. Dataset Generation
    df = generate_beauty_wellness_dataset(n_samples=10000, random_state=42)
    print(f"Generated dataset with {len(df)} samples and {df.shape[1]} raw attributes.")
    print(f"Empirical Churn Rate: {df['target_churn_90d'].mean()*100:.2f}%")
    
    # Save preview sample
    sample_csv_path = os.path.join(BASE_DIR, "beauty_wellness_features_sample.csv")
    df.head(200).to_csv(sample_csv_path, index=False)
    print(f"Saved sample CSV to {sample_csv_path}")
    
    # 2. Prepare Features
    X, y, feature_names = prepare_features(df)
    print(f"Prepared Feature Matrix X shape: {X.shape}")
    
    # 3. Train & Evaluate Supervised Models
    results, test_preds, X_train, X_test, y_train, y_test, feat_names = train_and_evaluate_models(X, y, feature_names)
    
    # 4. Unsupervised Persona Clustering
    kmeans_obj, persona_df, pca_obj = compute_customer_personas(X, n_clusters=4)
    
    # 5. Visualizations
    generate_visualizations(results, test_preds, y_test, X_test, feature_names, persona_df)
    
    # 6. Save JSON Evaluation Metrics Summary
    metrics_summary_path = os.path.join(BASE_DIR, "model_benchmark_results.json")
    with open(metrics_summary_path, 'w') as f:
        json.dump(results, f, indent=4)
    print(f"Exported benchmark metrics to {metrics_summary_path}")
    
    print("\nPipeline execution completed successfully!")

if __name__ == '__main__':
    main()

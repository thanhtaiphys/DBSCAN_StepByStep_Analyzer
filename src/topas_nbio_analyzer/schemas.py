"""Canonical column schemas for TOPAS-nBio DBSCAN and Step-by-Step .phsp ASCII files."""

from __future__ import annotations

DBSCAN_COLUMNS: tuple[str, ...] = (
    "Event_number",
    "Single_strand_breaks",
    "Double_strand_breaks",
    "Complex_strand_breaks",
    "Cluster_sizes",
    "Cluster_size_weights",
)

STEP_BY_STEP_COLUMNS: tuple[str, ...] = (
    "Energy_imparted_per_event",
    "Dose_per_event_Gy",
    "DSB/Gy/Gbp",
    "SSB/Gy/Gbp",
    "SB/Gy/Gbp",
    "SSB+/Gy/Gbp",
    "DSB+/Gy/Gbp",
    "MoreComplexDamage/Gy/Gbp",
    "BD/Gy/Gbp",
    "DSBs",
    "DSBs_Direct",
    "DSBs_Indirect",
    "DSBs_Hybrid",
    "DSBs_Direct_WithOneQuasiDirect",
    "DSBs_Direct_WithBothQuasiDirect",
    "DSBs_Hybrid_WithOneQuasiDirect",
    "SSBs",
    "SSBs_Direct",
    "SSBs_QuasiDirect",
    "SSBs_Indirect",
    "SBs",
    "SBs_Direct",
    "SBs_QuasiDirect",
    "SBs_Indirect",
    "SSB+s",
    "DSB+s",
    "More_complex_damages",
    "BDs",
    "BDs_Direct",
    "BDs_QuasiDirect",
    "BDs_Indirect",
    "Foci_150nm",
    "Foci_500nm",
)

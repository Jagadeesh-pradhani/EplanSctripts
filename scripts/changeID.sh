# =====================================================================
#  changeID.sh  -  interruption point connection rules
# =====================================================================
#  One rule per line:
#
#    Page : <source page> ; Placeholder : <placeholder tag> [; Targets : <pages>]
#
#  Page         Page holding the real interruption points (e.g. 801_A, 801_B).
#               Its points that are not yet cross-referenced are used, in order.
#  Placeholder  Tag of the temporary points to replace, written without the
#               leading "-". The * is a literal character, not a wildcard.
#  Targets      OPTIONAL. Only replace placeholders on these pages.
#               Comma-separated; a trailing * means "starts with".
#               Needed when two rules use the same placeholder.
#
#  Rules run top to bottom. Lines starting with # are comments.
# =====================================================================


# ---- Main cabinet --------------------------------------------------
# 0V
Page : =000+S1/320 ; Placeholder : 8*

# 24V
Page : =000+S1/311 ; Placeholder : X2*


# ---- Junction box --------------------------------------------------
# 24V and 0V use the same placeholder (9_D_U1*). Until Targets is added,
# the first rule takes every matching point and the second gets none.
# Replace the example page numbers below with the real ones.

# 24V
Page : =000+S1/313 ; Placeholder : 9_D_U1*
# Page : =000+S1/313 ; Placeholder : 9_D_U1* ; Targets : =000+S1/50*

# 0V
Page : =000+S1/321 ; Placeholder : 8_D_U1*
# Page : =000+S1/321 ; Placeholder : 9_D_U1* ; Targets : =000+S1/60*
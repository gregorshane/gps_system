"""
Five Star Route-Specific Geofence Exemptions Helper
Authority: Addendum_Five_Star_Route_Exemptions_11132026.docx
Effective: 2026-11-13 onwards
"""

def is_exempted_five_star_ofr(route: str, geofence: str) -> bool:
    """
    Evaluates whether a Five Star Out of Route event is exempted from encoding.
    
    Exemption Rules (Strict Route-Geofence Matching):
    1. Route 'Dingalan' -> Geofence 'Out of Route - Pangatian' (EXEMPTED)
    2. Route 'Pantabangan' -> Geofence 'Out of Route - Baluga' (EXEMPTED)
    3. Route 'San Jose' -> Geofence 'Out of Route - Talavera' or 'Out of Route - Sto. Niño' / 'Sto Nino' (EXEMPTED)
    
    Non-matching routes (e.g. Dagupan, Cabanatuan, Tuguegarao entering these zones)
    are NOT exempted and must be retained as normal OFR.
    """
    if not route or not geofence:
        return False
    
    r = str(route).strip().lower()
    g = str(geofence).strip().lower()
    
    # 1. Dingalan -> Pangatian
    if r == 'dingalan' and 'pangatian' in g:
        return True
        
    # 2. Pantabangan -> Baluga
    if r == 'pantabangan' and 'baluga' in g:
        return True
        
    # 3. San Jose -> Talavera or Sto. Niño
    if r == 'san jose':
        if 'talavera' in g:
            return True
        if 'sto' in g and ('nino' in g or 'niño' in g):
            return True
            
    return False

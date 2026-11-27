from telematics_system.analytics.dynamic_aggregator import get_company_telematics_summary

for comp in ['CISCO', 'BTCI', 'FNLT', 'MDL', 'Five Star']:
    res = get_company_telematics_summary(comp)
    k = res['kpis']
    f = res['fleet']
    mf = res['masterfiles']
    tot = f['total_fleet']
    ct = f['cartrack_units']
    vec = f['vectras_units']
    v_units = k['unique_violators']
    rate = k['participation_rate']
    pings = k['total_pings']
    curr_name = mf['current_name']
    prev_name = mf['previous_name']
    print(f"=== {comp} ===")
    print(f"  Fleet: {tot} units (Cartrack: {ct}, Vectras: {vec})")
    print(f"  Masterfiles: Current: {curr_name} | Previous: {prev_name}")
    print(f"  KPIs: Violators: {v_units}/{tot} ({rate}%), Pings: {pings}")

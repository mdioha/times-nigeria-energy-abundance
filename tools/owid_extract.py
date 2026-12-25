"""Rebuild data/owid_2024_selected.csv, the international comparison of Figure 13, from the two Our World in Data files.

Inputs (download them and give their paths):
  owid-energy-data.csv  github.com/owid/energy-data, commit e7897aed55b514b8d16e0a3d8f1518789ac3de31
  owid-co2-data.csv     github.com/owid/co2-data,    commit e830f0992c29d9d587330ac6c076a149315bc5a1

Modern primary energy per person, physical energy content (GJ): primary_energy_consumption (substitution method) less
hydro_, wind_, solar_, nuclear_ and other_renewable_consumption, plus hydro_, wind_ and solar_electricity as generated,
nuclear_electricity / 0.33 and other_renewable_consumption; TWh x 3.6 / population.
Energy CO2 per person (t): coal_co2 + oil_co2 + gas_co2 + flaring_co2 over population.
Cumulative energy CO2 to 2024 (Gt): cumulative_coal_co2 + cumulative_oil_co2 + cumulative_gas_co2 + cumulative_flaring_co2.

Usage: python tools/owid_extract.py <owid-energy-data.csv> <owid-co2-data.csv> [out.csv]
"""
import sys
import pandas as pd

ROWS = [('Canada', 'Canada'), ('United States', 'United States'), ('France', 'France'), ('Japan', 'Japan'), ('Germany', 'Germany'),
        ('China', 'China'), ('United Kingdom', 'United Kingdom'), ('Italy', 'Italy'), ('World', 'World average'), ('Brazil', 'Brazil'),
        ('India', 'India'), ('Africa', 'Africa'), ('Nigeria', 'Nigeria')]
YEAR = 2024


def main(energy, co2, out='data/owid_2024_selected.csv'):
    e = pd.read_csv(energy); e = e[e.year == YEAR].set_index('country')
    c = pd.read_csv(co2); c = c[c.year == YEAR].set_index('country')
    rows = []
    for k, label in ROWS:
        gj = None
        if k in e.index and pd.notna(e.loc[k, 'primary_energy_consumption']):
            r = e.loc[k]; f = lambda s: 0.0 if pd.isna(r[s]) else float(r[s])
            phys = (f('primary_energy_consumption') - f('hydro_consumption') - f('wind_consumption') - f('solar_consumption')
                    - f('nuclear_consumption') - f('other_renewable_consumption') + f('hydro_electricity') + f('wind_electricity')
                    + f('solar_electricity') + f('nuclear_electricity') / 0.33 + f('other_renewable_consumption'))
            gj = round(phys * 3.6 / float(r.population) * 1e6, 2)
        q = c.loc[k]; g = lambda s: 0.0 if pd.isna(q[s]) else float(q[s])
        t = round((g('coal_co2') + g('oil_co2') + g('gas_co2') + g('flaring_co2')) / float(q.population) * 1e6, 3)
        cum = round((g('cumulative_coal_co2') + g('cumulative_oil_co2') + g('cumulative_gas_co2') + g('cumulative_flaring_co2')) / 1000, 1)
        rows.append({'country': k, 'label': label, 'year': YEAR, 'gj': gj, 't_co2': t, 'cum_energy_co2_gt_to_2024': cum})
    pd.DataFrame(rows).to_csv(out, index=False)
    print('wrote', out)


if __name__ == '__main__':
    if len(sys.argv) < 3:
        sys.exit(__doc__)
    main(*sys.argv[1:4])

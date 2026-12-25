![Pilotage du poste clients — Freddy Asiani](docs/banner.svg)

# Pilotage du poste clients | Accounts receivable analytics

[Profil GitHub](https://github.com/Frederic-Asiani) · [Travaux sélectionnés](https://frederic-asiani.github.io/index.html#selection) · [Étude détaillée](https://frederic-asiani.github.io/projets/10-excel-recouvrement/)

**Data Analytics Studio · Freddy Asiani · Excel / Finance**

![Aperçu du tableau de bord Excel réellement exporté depuis le classeur](dashboard-preview.png)

## Français

**Problème métier.** Comment un responsable financier peut-il distinguer les créances à échéance des retards et prioriser les relances à partir des montants encore ouverts ?

### Tableau de bord interactif

[Télécharger le classeur Excel (.xlsx)](Pilotage-Creances-Clients.xlsx), ouvrir l’onglet **Dashboard** et choisir un segment (PME, grandes entreprises, institutions) ou une zone. Les **deux sélecteurs** alimentent les cinq KPI, deux graphiques natifs Excel, le classement des cinq clients à relancer et les indicateurs complémentaires. Les autres onglets contiennent la table structurée des factures, les formules transparentes et le guide d'utilisation.

### Résultats du scénario fictif

Arrêté le **31 décembre 2026** : 240 factures, 30 clients codés, 3 segments et 4 zones. Montants en USD.

| Indicateur | Valeur |
| --- | ---: |
| Facturé | 1 119 147,25 USD |
| Encaissé | 732 135,42 USD |
| Solde ouvert | 387 011,83 USD |
| Solde en retard | 324 575,73 USD |
| Taux en retard (montant / solde) | 83,87 % |
| Solde en retard de plus de 90 jours | 216 024,08 USD |
| Taux encaissé | 65,42 % |

Dans ce **scénario de stress simulé**, la tranche de plus de 90 jours représente 55,82 % du solde ouvert et le client fictif CL-013 présente le montant en retard le plus élevé (21 832,68 USD). Ce diagnostic suggère de contrôler les litiges, conditions de paiement et encaissements avant de prioriser les dossiers selon le montant et l'âge. Aucun résultat n'est attribuable à un client réel.

### Définitions et prudence

- **Solde = facturé − payé**. Créance en retard : solde strictement positif ET échéance antérieure au 31/12/2026. Une facture arrivant à échéance ce jour n'est pas en retard.
- **Taux en retard = solde en retard / solde ouvert**, et non le nombre de factures en retard ou le taux de défaut.
- **Tranches** : non échu, 1–30, 31–60, 61–90 et 91+ jours ; une seule tranche par facture ouverte.
- **Tendance mensuelle** : paiements cumulés à date, attribués au mois d’émission de chaque facture. Il ne s’agit pas d’un graphique de flux de trésorerie mensuels.
- Les données sont entièrement synthétiques, générées avec la graine reproductible 20261225. La date d’arrêté est fixe. Les dates de paiement, les litiges, le risque de crédit et les provisions ne sont pas modélisés.

## English

**Business question:** How can finance teams distinguish overdue balances from current receivables and prioritise collections based on amount and age?

[Download the native Excel workbook](Pilotage-Creances-Clients.xlsx). In **Dashboard**, select a customer segment and region to update every KPI, the two native Excel charts and the priority ranking. The workbook includes a structured invoice table, transparent calculation sheet and methodology guide.

This original, fully synthetic stress-test scenario comprises 240 invoices and 30 coded customers, with a fixed snapshot on 31 December 2026. The open balance is USD 387,011.83; USD 324,575.73 is overdue (**83.87%**), including USD 216,024.08 aged 91+ days. No actual business, institution, customer or credit-risk benchmark is represented.

Outstanding balances equal invoiced amounts less payments received by the cutoff. A balance is overdue only if positive and due date is strictly before the cutoff. The percentage is monetary overdue balance divided by open balance; the issuance-month chart is not a cash-flow time series. Collections prioritisation is descriptive and requires human review.

## Reproduction & validation

- [Native Excel workbook](Pilotage-Creances-Clients.xlsx)
- [CSV source](factures.csv) — original simulated data
- [Python generator](build_dashboard.py) — native formulas, format, charts and cached values
- [Computed results](results.json) — all 20 combinations of the segment/region selectors
- [Independent verification](verify_dashboard.py) and [validation report](validation.json)

```bash
pip install -r requirements.txt
python build_dashboard.py
python verify_dashboard.py
```

The preview is the first sheet of a real LibreOffice Calc PDF export, not a mock-up. Formula values are independently recomputed from the source CSV with decimal arithmetic; selected filter combinations were also recalculated in LibreOffice Calc. Microsoft Excel was not available in the test environment. Open the original workbook in Excel to use the native controls.

**Portfolio :** https://frederic-asiani.github.io/


---
**Freddy Asiani — Data Analytics Studio 2027** · [Portfolio](https://frederic-asiani.github.io/) · [LinkedIn](https://www.linkedin.com/in/freddy-asiani/)

## Contrôle qualité & périmètre / Quality review

Démonstration assistée, plages fixes de 240 factures et 30 clients, arrêtée au 31/12/2026. Ne pas modifier la date d’arrêté ou ajouter des lignes sans régénérer le fichier. La vérification indépendante des 20 combinaisons de filtres ne remplace pas un test natif Microsoft Excel.

[Contrôles réalisés, limites et améliorations](https://frederic-asiani.github.io/projets/10-excel-recouvrement/#qualite).

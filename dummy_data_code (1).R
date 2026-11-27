# =============================================================================
# Dummy Mpox Linelist Generator (Madagascar) — aligned with Quarto report code
# Produces an Excel file readable by the Quarto report with col_types = "text"
# Dates are stored as Excel serial numbers (so as.numeric() + origin works).
# =============================================================================

# install.packages(c("openxlsx", "dplyr", "lubridate"))

library(openxlsx)
library(dplyr)
library(lubridate)

set.seed(42)

# -----------------------------------------------------------------------------
# Helper: convert Date -> Excel serial (origin 1899-12-30)
# -----------------------------------------------------------------------------
to_excel_serial <- function(d) {
  out <- as.numeric(as.Date(d) - as.Date("1899-12-30"))
  ifelse(is.na(out), NA_character_, as.character(out))
}

wsample <- function(x, n, prob) sample(x, n, replace = TRUE, prob = prob)

# -----------------------------------------------------------------------------
# 1. Epi curve: daily case counts (rise -> peak -> decline)
# -----------------------------------------------------------------------------
start_date <- as.Date("2025-12-15")   # ~ epi week 51 / 2025
end_date   <- as.Date("2026-05-03")   # ~ epi week 18 / 2026
dates_seq  <- seq(start_date, end_date, by = "day")
n_days     <- length(dates_seq)

peak_day     <- round(n_days * 0.55)
curve        <- dnorm(seq_len(n_days), mean = peak_day, sd = 18)
curve        <- curve / max(curve)
daily_counts <- round(curve * 10 + rpois(n_days, lambda = 1))
daily_counts[daily_counts < 0] <- 0

notif_dates <- rep(dates_seq, times = daily_counts)
n <- length(notif_dates)
cat("Total cases generated:", n, "\n")

# -----------------------------------------------------------------------------
# 2. Geography — use region names the report explicitly filters on
# -----------------------------------------------------------------------------
geo <- data.frame(
  Region   = c("BOENY", "BOENY", "BOENY",
               "ANALAMANGA", "ANALAMANGA",
               "SOFIA", "SOFIA",
               "ATSIMO ANDREFANA", "ATSIMO ANDREFANA",
               "DIANA",
               "ATSINANANA", "VAKINANKARATRA", "HAUTE MATSIATRA",
               "MENABE", "VATOVAVY"),
  District = c("Mahajanga I", "Mahajanga II", "Marovoay",
               "Antananarivo Renivohitra", "Antananarivo Avaradrano",
               "Befandriana Nord", "Antsohihy",
               "Toliara I", "Betioky Atsimo",
               "Antsiranana I",
               "Toamasina I", "Antsirabe I", "Fianarantsoa I",
               "Morondava", "Manakara"),
  Commune  = c("Mahajanga I", "Mahajanga II", "Marovoay",
               "Antananarivo", "Sabotsy Namehana",
               "Befandriana", "Antsohihy",
               "Toliara", "Betioky",
               "Antsiranana",
               "Toamasina", "Antsirabe", "Fianarantsoa",
               "Morondava", "Manakara"),
  stringsAsFactors = FALSE
)

geo_prob <- c(0.18, 0.05, 0.04,   # BOENY (heavy)
              0.15, 0.07,         # ANALAMANGA
              0.08, 0.04,         # SOFIA
              0.07, 0.03,         # ATSIMO ANDREFANA
              0.08,               # DIANA
              0.06, 0.05, 0.04,   # other regions
              0.03, 0.03)

geo_idx  <- sample(seq_len(nrow(geo)), n, replace = TRUE, prob = geo_prob)
region   <- geo$Region[geo_idx]
district <- geo$District[geo_idx]
commune  <- geo$Commune[geo_idx]
lieu     <- wsample(c("SDSP", "Hopital", "CSB", "PFD", "Autres"),
                    n, c(0.45, 0.30, 0.15, 0.05, 0.05))

# -----------------------------------------------------------------------------
# 3. Case classification — use values the report recoder understands
#    Positif/positif -> Confirme; Suspect/Négatif/invalide/Probable -> Notifie
# -----------------------------------------------------------------------------
classification <- wsample(
  c("Positif", "Suspect", "Probable", "Négatif", "invalide", "Gueri"),
  n, c(0.30, 0.40, 0.07, 0.15, 0.05, 0.03)
)

conclusion <- case_when(
  classification == "Positif"  ~ "Confirmé",
  classification == "Suspect"  ~ "Suspect",
  classification == "Probable" ~ "Probable",
  classification == "Négatif"  ~ "Non cas",
  classification == "invalide" ~ "Non concluant",
  classification == "Gueri"    ~ "Guéri",
  TRUE ~ classification
)

# Diagnosis date — given to anything that was tested (Positif, Négatif, invalide)
date_diag <- as.Date(rep(NA, n))
tested_idx <- which(classification %in% c("Positif", "Négatif", "invalide"))
date_diag[tested_idx] <- notif_dates[tested_idx] +
  sample(2:8, length(tested_idx), replace = TRUE)

# -----------------------------------------------------------------------------
# 4. Demographics
# -----------------------------------------------------------------------------
age_years <- ifelse(runif(n) < 0.05,
                    0,
                    sample(15:60, n, replace = TRUE))
age_months <- ifelse(age_years == 0,
                     as.character(sample(1:11, n, replace = TRUE)),
                     "NON")

sexe <- wsample(c("M", "F"), n, c(0.45, 0.55))

sex_orient <- ifelse(age_years < 15, "NA",
                     wsample(c("Hétérosexuel", "Homosexuel", "Autre"),
                             n, c(0.80, 0.15, 0.05)))

fonction <- ifelse(age_years < 15, "NON RENSEIGNE",
                   wsample(c("Travailleur de sexe", "Commerçant", "Étudiant",
                             "Agriculteur", "Sans emploi", "Fonctionnaire",
                             "NON RENSEIGNE"),
                           n, c(0.20, 0.15, 0.15, 0.15, 0.15, 0.10, 0.10)))

enceinte <- ifelse(sexe == "F" & age_years >= 15 & age_years <= 49,
                   wsample(c("Oui", "Non"), n, c(0.10, 0.90)),
                   "Non")
sa <- ifelse(enceinte == "Oui",
             paste0(sample(8:38, n, replace = TRUE), " SA"), "")

# -----------------------------------------------------------------------------
# 5. HIV / immunodepression — use values the report filters on
#    The HIV plot keeps "HIV Positive" and "HIV negative", drops Non Fait / Inconnu / NON RENSEIGNE
# -----------------------------------------------------------------------------
immunodep  <- wsample(c("Oui", "NON"), n, c(0.25, 0.75))
statut_vih <- ifelse(immunodep == "Oui",
                     wsample(c("HIV Positive", "HIV negative",
                               "NON RENSEIGNE", "Non Fait"),
                             n, c(0.55, 0.20, 0.15, 0.10)),
                     wsample(c("HIV negative", "NON RENSEIGNE",
                               "HIV Positive", "Non Fait"),
                             n, c(0.55, 0.25, 0.10, 0.10)))

cd4 <- ifelse(statut_vih == "HIV Positive",
              as.character(sample(150:800, n, replace = TRUE)),
              "Non Fait")

# Vaccination
vaccin    <- wsample(c("OUI", "NON"), n, c(0.05, 0.95))
date_vacc <- ifelse(vaccin == "OUI",
                    to_excel_serial(notif_dates - sample(30:180, n, replace = TRUE)),
                    NA_character_)

# -----------------------------------------------------------------------------
# 6. Clinical
# -----------------------------------------------------------------------------
symptomes <- wsample(c("Fièvre, éruption cutanée",
                       "Fièvre, adénopathies, éruption cutanée",
                       "Fièvre, l'éruption cut à J3",
                       "Fièvre, céphalées, éruption cutanée",
                       "Éruption cutanée, démangeaisons"),
                     n, c(0.30, 0.25, 0.20, 0.15, 0.10))

date_debut  <- notif_dates - sample(3:10, n, replace = TRUE)
taux_detect <- as.character(as.numeric(notif_dates - date_debut))

manif_clin <- wsample(c("éruption cutanée", "éruption vésiculaire",
                        "éruption pustuleuse", "lésions génitales"),
                      n, c(0.50, 0.20, 0.20, 0.10))
date_erupt <- date_debut + sample(1:4, n, replace = TRUE)

autres_manif <- wsample(c("Démangeaison (vagin)", "Refus de tétée",
                          "Courbature, démangeaison", "Asthénie",
                          "Douleur génitale", "Aucune"),
                        n, c(0.15, 0.05, 0.20, 0.20, 0.15, 0.25))

ist <- wsample(c("Non", "Syphilis", "Gonorrhée", "Chlamydia"),
               n, c(0.85, 0.07, 0.05, 0.03))

traitements <- wsample(c("genta, ceftri, complexe B",
                         "Ampi, genta, dexamethasone",
                         "sous genta inj 2Amp/j",
                         "Doxycycline, Chlorphéniramine",
                         "Symptomatique uniquement",
                         "Aucun traitement"),
                       n, c(0.25, 0.20, 0.15, 0.15, 0.15, 0.10))

# Hospitalisation MUST match regex ^oui$ / ^non$ for hosp1 to work
hospi      <- wsample(c("Oui", "Non"), n, c(0.30, 0.70))
pec_intens <- wsample(c("Oui", "Non"), n, c(0.10, 0.90))

evolution  <- wsample(c("Bonne", "En cours", "Décès", "Perdu de vue"),
                      n, c(0.70, 0.20, 0.03, 0.07))

# date_de_deces: "Non" when not deceased (matches report's `date_de_deces != "Non"` check)
date_deces <- ifelse(evolution == "Décès",
                     to_excel_serial(notif_dates + sample(5:20, n, replace = TRUE)),
                     "Non")

# -----------------------------------------------------------------------------
# 7. Exposure / travel / animal contact
# -----------------------------------------------------------------------------
lien_epi   <- wsample(c("Oui", "Non"), n, c(0.40, 0.60))
exposition <- ifelse(lien_epi == "Oui",
                     wsample(c("Contact familial", "Contact sexuel",
                               "Contact professionnel", "Contact communautaire"),
                             n, c(0.35, 0.30, 0.15, 0.20)),
                     "Aucune")
exp_detail <- ifelse(lien_epi == "Oui",
                     wsample(c("Cas index dans le ménage",
                               "Partenaire sexuel symptomatique",
                               "Collègue de travail malade",
                               "Voisin avec éruption"),
                             n, c(0.30, 0.30, 0.20, 0.20)),
                     "")

voyage_21j  <- wsample(c("Oui", "Non"), n, c(0.15, 0.85))
voyage_mada <- ifelse(voyage_21j == "Oui",
                      wsample(c("Antananarivo", "Toamasina", "Mahajanga",
                                "Antsiranana", "Non"),
                              n, c(0.25, 0.20, 0.20, 0.15, 0.20)),
                      "Non")
voyage_ext  <- ifelse(voyage_21j == "Oui",
                      wsample(c("Non", "Comores", "France", "Maurice"),
                              n, c(0.80, 0.10, 0.05, 0.05)),
                      "Non")

contact_animal <- wsample(c("Non", "chien", "chat", "rongeur"),
                          n, c(0.75, 0.12, 0.10, 0.03))

mode_trans <- wsample(c("Direct", "Indirect", "vertical", "autre", "Inconnu"),
                      n, c(0.50, 0.30, 0.03, 0.07, 0.10))

# -----------------------------------------------------------------------------
# 8. Sampling — keywords must drive the collection_type regex:
#    "sang" + "crout" -> Blood and swab
#    "crout" / "cut" / "villon" only -> Swab only
#    "sang" only -> Blood only
#    "pharynge" -> Throat swab
# -----------------------------------------------------------------------------
prelev <- ifelse(classification %in% c("Positif", "Négatif", "invalide", "Probable"),
                 "Oui",
                 wsample(c("Oui", "Non"), n, c(0.40, 0.60)))

date_prelev <- ifelse(prelev == "Oui",
                      to_excel_serial(notif_dates + sample(0:3, n, replace = TRUE)),
                      NA_character_)

labo <- ifelse(prelev == "Oui",
               wsample(c("IPM", "LA2M", "LA2M, IPM"), n, c(0.45, 0.35, 0.20)),
               "")

type_prelev <- ifelse(prelev == "Oui",
                      wsample(c("Sang et croute",   # Blood and swab
                                "naso pharynge",    # Throat swab
                                "croute",           # Swab only
                                "sang"),            # Blood only
                              n, c(0.40, 0.25, 0.20, 0.15)),
                      "")

# -----------------------------------------------------------------------------
# 9. Assemble — column names must match clean_names() output in the report.
#    clean_names() converts the original French headers to snake_case ASCII.
#    We use the *original* headers (with accents/punctuation) so clean_names()
#    in the report produces the same names the code references, e.g.
#    classification_de_cas_cas_suspect_confirme_probable_non_cas,
#    statut_vih_confirme_negatif_non_renseigne,
#    type_de_prelevement_sang_naso_pharynge_croute, etc.
# -----------------------------------------------------------------------------
linelist <- data.frame(
  `CAS`                                                                 = seq_len(n),
  `Région`                                                              = region,
  `District`                                                            = district,
  `Lieu de notification (Hopital, CSB, PFD, SDSP, autres)`              = lieu,
  `Nom Commune`                                                         = commune,
  `Date de notification`                                                = to_excel_serial(notif_dates),
  `Classification de cas( cas suspect, confirmé, probable, non cas)`    = classification,
  `Conclusion`                                                          = conclusion,
  `Date de diagnostic`                                                  = to_excel_serial(date_diag),
  `Age (année)`                                                         = age_years,
  `Age (mois)`                                                          = age_months,
  `Sexe`                                                                = sexe,
  `Sexual Orientation (hétérosexuel, homosexuel, autre)`                = sex_orient,
  `Fonction`                                                            = fonction,
  `Enceinte Non , Oui)`                                                 = enceinte,
  `Si oui, SA`                                                          = sa,
  `Immunodeprimé(Oui, NON)`                                             = immunodep,
  `Statut VIH( confirmé, Negatif, NON RENSEIGNE)`                       = statut_vih,
  `Cellules CD4`                                                        = cd4,
  `Vaccin MPOX`                                                         = vaccin,
  `Si oui, Date de vaccination`                                         = date_vacc,
  `Symptomes( Déf de cas)`                                              = symptomes,
  `Date de début des signes`                                            = to_excel_serial(date_debut),
  `Taux de détection`                                                   = taux_detect,
  `Principales manifestations cliniques`                                = manif_clin,
  `Date d'apparition des éruptions`                                     = to_excel_serial(date_erupt),
  `Autres manifestation( Autre que déf de cas)`                         = autres_manif,
  `IST Non VIH`                                                         = ist,
  `Traitements reçus`                                                   = traitements,
  `Hospitalisation`                                                     = hospi,
  `PEC Intensive`                                                       = pec_intens,
  `Evolution`                                                           = evolution,
  `Date de décès`                                                       = date_deces,
  `Lien épidémiologique (Oui, Non)`                                     = lien_epi,
  `Exposition`                                                          = exposition,
  `Exposition en détail`                                                = exp_detail,
  `Voyage 21j (Oui, Non)`                                               = voyage_21j,
  `Notion de voyage à Madagascar (autres zones)`                        = voyage_mada,
  `Notion de voyage à l'extérieur (régional)`                           = voyage_ext,
  `Contact avec un animal(chien,chat,….)`                               = contact_animal,
  `Mode de Transmission (Direct, Indirect, vertical, autre)`            = mode_trans,
  `Prélèvement (Oui ou Non)`                                            = prelev,
  `Date de prélèvement`                                                 = date_prelev,
  `Laboratoire (IPM ou LA2M)`                                           = labo,
  `Type de prélèvement( sang, naso pharyngé, croute`                    = type_prelev,
  check.names = FALSE,
  stringsAsFactors = FALSE
)

# -----------------------------------------------------------------------------
# 10. Sanity checks
# -----------------------------------------------------------------------------
cat("\n--- Cases per region ---\n");          print(table(linelist$`Région`))
cat("\n--- Case status distribution ---\n");  print(table(classification))
cat("\n--- Daily epi curve (head/tail) ---\n")
epi <- linelist %>%
  mutate(d = as.Date(as.numeric(`Date de notification`), origin = "1899-12-30")) %>%
  count(d)
print(head(epi, 10)); print(tail(epi, 10))

# -----------------------------------------------------------------------------
# 11. Write Excel
# -----------------------------------------------------------------------------
out_file <- "mpox_linelist_dummy.xlsx"
write.xlsx(linelist, out_file, overwrite = TRUE)
cat("\n✅ Written:", normalizePath(out_file), "— rows:", nrow(linelist), "\n")

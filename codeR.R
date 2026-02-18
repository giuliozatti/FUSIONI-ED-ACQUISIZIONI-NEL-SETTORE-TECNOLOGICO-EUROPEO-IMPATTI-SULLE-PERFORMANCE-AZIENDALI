install.packages("dplyr")
install.packages("reshape2")
install.packages("openxlsx")
install.packages("DescTools")
install.packages("gridExtra")
install.packages("ggplot2")
install.packages("plotly")
install.packages("tidyr")
install.packages(c("plm", "lmtest", "car", "stargazer", "kableExtra","knitr","clubSandwich"))

setwd("C:/Users/giuli/OneDrive/Desktop/uni/magistrale/5 anno uni/ECONOMIA E DINAMICA IND/prof ugolini/progetto")

# dplyr: Per la manipolazione dei dati
library(dplyr)
# reshape2: Per la trasformazione dei dati tra formati wide e long
library(reshape2)
# openxlsx: Per leggere e scrivere file Excel
library(openxlsx)
# DescTools: Per strumenti statistici avanzati
library(DescTools)
# ggplot2: Per la creazione di grafici
library(ggplot2)
# gridExtra: Per la gestione di più grafici in un'unica visualizzazione
library(gridExtra)
# knitr: Per la creazione di report dinamici
library(knitr)
# car: Per funzioni statistiche avanzate e modelli di regressione
library(car)
# lmtest: Per eseguire test diagnostici su modelli di regressione
library(lmtest)
# plm: Per l'analisi di modelli panel data
library(plm)
# clubSandwich: Per stime robuste degli errori standard nei modelli
library(clubSandwich)
library(stargazer)

#SISTEMAZIONE DATI#

# Return on Equity (ROE)
ROE <- read.xlsx("dati.xlsx", sheet = "ROE")
# Return on Assets (ROA)
ROA <- read.xlsx("dati.xlsx", sheet = "ROA")
# Valore di mercato rispetto al valore contabile (Tobin's Q)
TOBINQ <- read.xlsx("dati.xlsx", sheet = "TOBINQ")
# Margine operativo lordo (EBITDA)
EBITDA <- read.xlsx("dati.xlsx", sheet = "EBITDA")
# Totale degli asset
TOT_ASSET <- read.xlsx("dati.xlsx", sheet = "TOT_ASSET")
# Ricavi dalle vendite
SALES_REV_TURN <- read.xlsx("dati.xlsx", sheet = "SALES_REV_TURN")
# Debito a breve e lungo termine
SHORT_AND_LONG_DEBT <- read.xlsx("dati.xlsx", sheet = "SHORT_AND_LONG_DEBT")
# Spese in ricerca e sviluppo (R&D)
ReD <- read.xlsx("dati.xlsx", sheet = "R&D")
# Capitalizzazione di mercato
MARKETCAPITALIZATION <- read.xlsx("dati.xlsx", sheet = "MARKETCAPITALIZATION")
# Valore di mercato rispetto al valore contabile
MARKETBOOKVALUE <- read.xlsx("dati.xlsx", sheet = "MARKETBOOKVALUE")

# Rimozione dei duplicati per ogni dataset
ROE <- ROE %>% distinct(Ticker, .keep_all = TRUE)               # Rimuove duplicati nel dataset ROE
ROA <- ROA %>% distinct(Ticker, .keep_all = TRUE)               # Rimuove duplicati nel dataset ROA
TOBINQ <- TOBINQ %>% distinct(Ticker, .keep_all = TRUE)         # Rimuove duplicati nel dataset TOBINQ
EBITDA <- EBITDA %>% distinct(Ticker, .keep_all = TRUE)         # Rimuove duplicati nel dataset EBITDA
TOT_ASSET <- TOT_ASSET %>% distinct(Ticker, .keep_all = TRUE)   # Rimuove duplicati nel dataset TOT_ASSET
SALES_REV_TURN <- SALES_REV_TURN %>% distinct(Ticker, .keep_all = TRUE) # Rimuove duplicati nel dataset SALES_REV_TURN
SHORT_AND_LONG_DEBT <- SHORT_AND_LONG_DEBT %>% distinct(Ticker, .keep_all = TRUE) # Rimuove duplicati nel dataset SHORT_AND_LONG_DEBT
ReD <- ReD %>% distinct(Ticker, .keep_all = TRUE)               # Rimuove duplicati nel dataset ReD
MARKETCAPITALIZATION <- MARKETCAPITALIZATION %>% distinct(Ticker, .keep_all = TRUE) # Rimuove duplicati nel dataset MARKETCAPITALIZATION
MARKETBOOKVALUE <- MARKETBOOKVALUE %>% distinct(Ticker, .keep_all = TRUE)           # Rimuove duplicati nel dataset MARKETBOOKVALUE

# Converte i dataset in formato long (melt)
years_char <- as.character(2015:2025)

ROE[years_char] <- lapply(ROE[years_char], as.numeric)
ROE_melt <- melt(ROE)                                   # Trasforma ROE
ROA[years_char] <- lapply(ROA[years_char], as.numeric)
ROA_melt <- melt(ROA)                                   # Trasforma ROA
TOBINQ[years_char] <- lapply(TOBINQ[years_char], as.numeric)
TOBINQ_melt <- melt(TOBINQ)                             # Trasforma TOBINQ
EBITDA[years_char] <- lapply(EBITDA[years_char], as.numeric)
EBITDA_melt <- melt(EBITDA)                             # Trasforma EBITDA
TOT_ASSET[years_char] <- lapply(TOT_ASSET[years_char], as.numeric)
TOT_ASSET_melt <- melt(TOT_ASSET)                       # Trasforma TOT_ASSET
SALES_REV_TURN[years_char] <- lapply(SALES_REV_TURN[years_char], as.numeric)
SALES_REV_TURN_melt <- melt(SALES_REV_TURN)             # Trasforma SALES_REV_TURN
SHORT_AND_LONG_DEBT[years_char] <- lapply(SHORT_AND_LONG_DEBT[years_char], as.numeric)
SHORT_AND_LONG_DEBT_melt <- melt(SHORT_AND_LONG_DEBT)   # Trasforma SHORT_AND_LONG_DEBT
ReD[years_char] <- lapply(ReD[years_char], as.numeric)
ReD_melt <- melt(ReD)                                   # Trasforma ReD
MARKETCAPITALIZATION[years_char] <- lapply(MARKETCAPITALIZATION[years_char], as.numeric)
MARKETCAPITALIZATION_melt <- melt(MARKETCAPITALIZATION) # Trasforma MARKETCAPITALIZATION
MARKETBOOKVALUE[years_char] <- lapply(MARKETBOOKVALUE[years_char], as.numeric)
MARKETBOOKVALUE_melt <- melt(MARKETBOOKVALUE)           # Trasforma MARKETBOOKVALUE

# Rinomina le colonne per uniformità
colnames(ROE_melt) <- c("Ticker", "Year", "ROE")
colnames(ROA_melt) <- c("Ticker", "Year", "ROA")
colnames(TOBINQ_melt) <- c("Ticker", "Year", "TOBINQ")
colnames(EBITDA_melt) <- c("Ticker", "Year", "EBITDA")
colnames(TOT_ASSET_melt) <- c("Ticker", "Year", "TOT_ASSET")
colnames(SALES_REV_TURN_melt) <- c("Ticker", "Year", "SALES_REV_TURN")
colnames(SHORT_AND_LONG_DEBT_melt) <- c("Ticker", "Year", "SHORT_AND_LONG_DEBT")
colnames(ReD_melt) <- c("Ticker", "Year", "ReD")
colnames(MARKETCAPITALIZATION_melt) <- c("Ticker", "Year", "MARKETCAPITALIZATION")
colnames(MARKETBOOKVALUE_melt) <- c("Ticker", "Year", "MARKETBOOKVALUE")


# Unisci i dataset passo dopo passo
Dataset_1 <- merge(ROA_melt, ROE_melt, by = c("Ticker", "Year"), all = TRUE)
Dataset_2 <- merge(Dataset_1, TOBINQ_melt, by = c("Ticker", "Year"), all = TRUE)
Dataset_3 <- merge(Dataset_2, EBITDA_melt, by = c("Ticker", "Year"), all = TRUE)
Dataset_4 <- merge(Dataset_3, TOT_ASSET_melt, by = c("Ticker", "Year"), all = TRUE)
Dataset_5 <- merge(Dataset_4, SALES_REV_TURN_melt, by = c("Ticker", "Year"), all = TRUE)
Dataset_6 <- merge(Dataset_5, SHORT_AND_LONG_DEBT_melt, by = c("Ticker", "Year"), all = TRUE)
Dataset_7 <- merge(Dataset_6, ReD_melt, by = c("Ticker", "Year"), all = TRUE)
Dataset_8 <- merge(Dataset_7, MARKETCAPITALIZATION_melt, by = c("Ticker", "Year"), all = TRUE)
Dataset_9 <- merge(Dataset_8, MARKETBOOKVALUE_melt, by = c("Ticker", "Year"), all = TRUE)

Database_no_na <- Dataset_9 %>%
  group_by(Ticker) %>%                   # Raggruppa i dati per Ticker
  filter(all(!is.na(across(everything())))) %>% # Mantiene solo le righe senza NA
  ungroup()                              # Rimuove la struttura di raggruppamento
#contami quanti ticker unici ci sono
num_ticker_unici <- n_distinct(Database$Ticker)

Database_no_na$ReD[Database_no_na$ReD == 0] <- 0.000001               # Ricerca e sviluppo
Database_no_na$SHORT_AND_LONG_DEBT[Database_no_na$SHORT_AND_LONG_DEBT == 0] <- 0.000001  # Debiti a breve e lungo termine

Database_0 <- Database_no_na %>%
  filter(
    EBITDA > 0,                 # Margine operativo lordo positivo
    SALES_REV_TURN > 0,         # Ricavi delle vendite positivi
    TOT_ASSET > 0,              # Totale degli asset positivo
    SHORT_AND_LONG_DEBT > 0,    # Debiti a breve e lungo termine positivi
    ReD > 0,                    # Spese in ricerca e sviluppo positive
    MARKETCAPITALIZATION > 0    # Capitalizzazione di mercato positiva
  )

Database <- Database_0 %>% 
  mutate(Year = as.numeric(as.character(Year))) %>%   # Trasforma l'anno in formato numerico
  filter(Year >= 2015 & Year <= 2025) %>%             # Filtra gli anni tra il 2014 e il 2023
  group_by(Ticker) %>%                                # Raggruppa i dati per Ticker
  filter(n() == 11) %>%                               # Mantiene solo i Ticker con 10 anni di dati
  ungroup()  

Database$EBITDA <- log(Database$EBITDA)                         # Logaritmo del Margine Operativo Lordo
Database$SALES_REV_TURN <- log(Database$SALES_REV_TURN)         # Logaritmo dei Ricavi delle Vendite
Database$TOT_ASSET <- log(Database$TOT_ASSET)                   # Logaritmo del Totale degli Asset
Database$SHORT_AND_LONG_DEBT <- log(Database$SHORT_AND_LONG_DEBT) # Logaritmo dei Debiti a Breve e Lungo Termine
Database$ReD <- log(Database$ReD)                               # Logaritmo delle Spese in Ricerca e Sviluppo
Database$MARKETCAPITALIZATION <- log(Database$MARKETCAPITALIZATION) # Logaritmo della Capitalizzazione di Mercato

calcola_statistiche <- function(x) {
  return(c(
    Media = mean(x, na.rm = TRUE),                 # Calcola la media, ignorando i valori NA
    Mediana = median(x, na.rm = TRUE),             # Calcola la mediana, ignorando i valori NA
    Deviazione_Standard = sd(x, na.rm = TRUE),     # Calcola la deviazione standard, ignorando i valori NA
    P10 = quantile(x, 0.1, na.rm = TRUE),          # Percentile 10
    P25 = quantile(x, 0.25, na.rm = TRUE),         # Percentile 25 (primo quartile)
    P50 = quantile(x, 0.5, na.rm = TRUE),          # Percentile 50 (mediana)
    P75 = quantile(x, 0.75, na.rm = TRUE),         # Percentile 75 (terzo quartile)
    P90 = quantile(x, 0.9, na.rm = TRUE),          # Percentile 90
    Massimo = max(x, na.rm = TRUE),                # Valore massimo
    Minimo = min(x, na.rm = TRUE)                  # Valore minimo
  ))
}

statistiche <- Database[, 3:12] %>%
  reframe(across(everything(), calcola_statistiche))
statistiche_t <- as.data.frame(t(statistiche))                # Traspone la tabella
colnames(statistiche_t) <- c("Media", "Mediana",              # Rinomina le colonne
                             "Deviazione_Standard", "P10", 
                             "P25", "P50", "P75", "P90", 
                             "Massimo", "Minimo")
statistiche_t$Indicatore <- rownames(statistiche_t)           # Aggiunge i nomi degli indicatori come colonna
rownames(statistiche_t) <- NULL                               # Rimuove i nomi delle righe

statistiche_t <- statistiche_t %>%
  relocate(Indicatore, .before = everything())

# Visualizza il risultato
kable(statistiche_t, caption = "Statistiche Descrittive delle Variabili Numeriche")

# Windsorizza ogni variabile selezionata al 1° e 99° percentile
Database$ROA <- Winsorize(Database$ROA,val=quantile(Database$ROA,probs = c(0.01, 0.99) , na.rm = TRUE, type = 7))
Database$ROE <- Winsorize(Database$ROE,val=quantile(Database$ROE,probs = c(0.01, 0.99) , na.rm = TRUE, type = 7))
Database$TOBINQ<- Winsorize(Database$TOBINQ,val=quantile(Database$TOBINQ,probs = c(0.01, 0.99) , na.rm = TRUE, type = 7))
Database$EBITDA <- Winsorize(Database$EBITDA,val=quantile(Database$EBITDA,probs = c(0.01, 0.99) , na.rm = TRUE, type = 7))
Database$MARKETCAPITALIZATION <- Winsorize(Database$MARKETCAPITALIZATION,val=quantile(Database$MARKETCAPITALIZATION,probs = c(0.01, 0.99) , na.rm = TRUE, type = 7))
Database$MARKETBOOKVALUE <- Winsorize(Database$MARKETBOOKVALUE,val=quantile(Database$MARKETBOOKVALUE,probs = c(0.01, 0.99) , na.rm = TRUE, type = 7))
Database$TOT_ASSET <- Winsorize(Database$TOT_ASSET,val=quantile(Database$TOT_ASSET,probs = c(0.01, 0.99) , na.rm = TRUE, type = 7))
Database$SHORT_AND_LONG_DEBT <- Winsorize(Database$SHORT_AND_LONG_DEBT,val=quantile(Database$SHORT_AND_LONG_DEBT,probs = c(0.01, 0.99) , na.rm = TRUE, type = 7))
Database$SALES_REV_TURN <- Winsorize(Database$SALES_REV_TURN,val=quantile(Database$SALES_REV_TURN,probs = c(0.01, 0.99) , na.rm = TRUE, type = 7))
Database$ReD <- Winsorize(Database$ReD,val=quantile(Database$ReD,probs = c(0.01, 0.99) , na.rm = TRUE, type = 7))

# Calcola le statistiche per le colonne numeriche specificate
statistiche <- Database[, 3:12] %>%
  reframe(across(everything(), calcola_statistiche))
# Trasporre la tabella per una migliore leggibilità
statistiche_t <- as.data.frame(t(statistiche))
colnames(statistiche_t) <- c("Media", "Mediana", "Deviazione_Standard", "P10", "P25", "P50", "P75", "P90", "Massimo", "Minimo")
statistiche_t$Indicatore <- rownames(statistiche_t)  # Aggiungi i nomi degli indicatori
rownames(statistiche_t) <- NULL                      # Rimuovi i nomi delle righe
statistiche_t <- statistiche_t %>%
  relocate(Indicatore, .before = everything())
##### Visualizzazione delle statistiche #####
# Usa kable per creare una tabella ben formattata
kable(
  statistiche_t, 
  caption = "Statistiche Descrittive delle Variabili Numeriche",
)

# Calcola la matrice di correlazione
# Carica il pacchetto necessario
library(corrplot)
cor_matrix <- cor(Database[,3:12], use = "complete.obs")
# Visualizza la matrice di correlazione
print(cor_matrix)
##### Grafico della Matrice di Correlazione #####
# Genera il grafico di correlazione
corrplot::corrplot(cor_matrix, method = "color", type = "upper", 
                   tl.col = "black", tl.srt = 45,   # Colore e orientamento delle etichette
                   tl.cex = 0.7,  # Dimensione etichette
                   number.cex = 0.7,  # Dimensione numeri
                   addCoef.col = "black", mar = c(0, 0, 0, 0))         # Mostra i coefficienti di correlazione

#calcolo lag var
Database <- Database %>%
  arrange(Ticker, Year) %>% 
  group_by(Ticker) %>%                            # Raggruppa i dati per Ticker
  mutate(
    ROA_lag = dplyr::lag(ROA),                           # Lag della variabile ROA
    ROE_lag = dplyr::lag(ROE),                           # Lag della variabile ROE
    TOBINQ_lag = dplyr::lag(TOBINQ),                     # Lag della variabile TOBINQ
    EBITDA_lag = dplyr::lag(EBITDA)                      # Lag della variabile EBITDA
  ) %>%
  ungroup()                                       # Rimuove la struttura di raggruppamento

# Variabile per identificare anni successivi al 2019 (post-M&A)
Database <- Database %>%
  mutate(Year_MA = ifelse(Year >= 2020, 1, 0))  # 1 se Year >= 2020, altrimenti 0
# Variabile per identificare anni di pandemia Covid-19
Database <- Database %>%
  mutate(Year_Covid = ifelse(Year >= 2020 & Year <= 2021, 1, 0))  # 1 se 2020 <= Year <= 2021, altrimenti 0

# Salva il data frame combinato in un file Excel
write.xlsx(Database, "Results\\Database_final.xlsx")

Database=read.xlsx("Database_final.xlsx")

#GRAFICI
#ROA
plot_ROA <- Database %>%
  group_by(Year) %>%                                  # Raggruppa i dati per anno
  summarise(Media_ROA = mean(ROA, na.rm = TRUE)) %>%  # Calcola la media del ROA, ignorando i valori NA
  ggplot(aes(x = Year, y = Media_ROA)) +              # Specifica gli assi
  geom_line(color = "blue", size = 1) +               # Aggiunge una linea blu più spessa
  geom_point(color = "red", size = 2) +               # Aggiunge punti rossi per evidenziare i dati
  scale_x_continuous(
    breaks = unique(Database$Year),                  # Mostra tutti gli anni unici
    labels = unique(Database$Year)                   # Etichette corrispondenti agli anni
  ) +
  labs(
    title = "Media Annuale del ROA",                 # Titolo del grafico
    x = "Anno",                                      # Etichetta asse X
    y = "Media ROA"                                  # Etichetta asse Y
  ) +
  theme_minimal(base_size = 14) +                    # Tema minimale con caratteri più grandi
  theme(
    plot.title = element_text(hjust = 0.5, face = "bold"),  # Titolo centrato e in grassetto
    axis.text.x = element_text(angle = 45, hjust = 1)      # Ruota le etichette dell'asse X per leggibilità
  )
# Visualizza il grafico
plot_ROA

#ROE
plot_ROE <- Database %>%
  group_by(Year) %>%                                  # Raggruppa i dati per anno
  summarise(Media_ROE = mean(ROE, na.rm = TRUE)) %>%  # Calcola la media del ROE ignorando i valori NA
  ggplot(aes(x = Year, y = Media_ROE)) +              # Specifica gli assi
  geom_line(color = "blue", size = 1) +               # Aggiunge una linea blu più spessa
  geom_point(color = "red", size = 2) +               # Aggiunge punti rossi per evidenziare i dati
  scale_x_continuous(
    breaks = unique(Database$Year),                  # Mostra tutti gli anni presenti nel dataset
    labels = unique(Database$Year)                   # Etichette corrispondenti agli anni
  ) +
  labs(
    title = "Media Annuale del ROE",                 # Titolo del grafico
    x = "Anno",                                      # Etichetta asse X
    y = "Media ROE"                                  # Etichetta asse Y
  ) +
  theme_minimal(base_size = 14) +                    # Tema minimale con caratteri più grandi
  theme(
    plot.title = element_text(hjust = 0.5, face = "bold"),  # Titolo centrato e in grassetto
    axis.text.x = element_text(angle = 45, hjust = 1)      # Ruota le etichette dell'asse X per leggibilità
  )
# Visualizza il grafico
plot_ROE

#TOBINQ
plot_TOBINQ <- Database %>%
  group_by(Year) %>%                                     # Raggruppa i dati per anno
  summarise(Media_TOBINQ = mean(TOBINQ, na.rm = TRUE)) %>%  # Calcola la media ignorando i valori NA
  ggplot(aes(x = Year, y = Media_TOBINQ)) +              # Specifica gli assi
  geom_line(color = "blue", size = 1) +                  # Aggiunge una linea blu
  geom_point(color = "red", size = 2) +                  # Aggiunge punti rossi
  scale_x_continuous(
    breaks = unique(Database$Year),                     # Mostra ogni anno presente
    labels = unique(Database$Year)                      # Etichette degli anni
  ) +
  labs(
    title = "Media Annuale del TOBINQ",                 # Titolo del grafico
    x = "Anno",                                         # Etichetta asse X
    y = "Media TOBINQ"                                  # Etichetta asse Y
  ) +
  theme_minimal(base_size = 14) +                       # Tema minimale
  theme(
    plot.title = element_text(hjust = 0.5, face = "bold"),  # Titolo centrato e in grassetto
    axis.text.x = element_text(angle = 45, hjust = 1)      # Ruota le etichette dell'asse X
  )
# Visualizza il grafico
plot_TOBINQ

#EBITDA
plot_EBITDA <- Database %>%
  group_by(Year) %>%                                  # Raggruppa i dati per anno
  summarise(Media_EBITDA = mean(EBITDA, na.rm = TRUE)) %>%  # Calcola la media ignorando i valori NA
  ggplot(aes(x = Year, y = Media_EBITDA)) +           # Specifica gli assi
  geom_line(color = "blue", size = 1) +               # Aggiunge una linea blu
  geom_point(color = "red", size = 2) +               # Aggiunge punti rossi
  scale_x_continuous(
    breaks = unique(Database$Year),                  # Mostra tutti gli anni presenti
    labels = unique(Database$Year)                   # Etichette corrispondenti
  ) +
  labs(
    title = "Media Annuale del EBITDA",              # Titolo del grafico
    x = "Anno",                                      # Etichetta asse X
    y = ""                                           # Nessuna etichetta per asse Y
  ) +
  theme_minimal(base_size = 14) +                    # Tema minimale con caratteri più grandi
  theme(
    plot.title = element_text(hjust = 0.5, face = "bold"),  # Titolo centrato e in grassetto
    axis.text.x = element_text(angle = 45, hjust = 1)      # Ruota le etichette dell'asse X
  )
# Visualizza il grafico
plot_EBITDA

grid.arrange(plot_ROA, plot_ROE, plot_TOBINQ, plot_EBITDA, ncol = 2)  # Layout con 2 colonne

#ANALISI PANEL DATA
# Il modello di regressione utilizza ROA come variabile dipendente.
lm_model <- lm(
  ROA ~ ROA_lag + Year_MA + Year_Covid +
    TOT_ASSET + SALES_REV_TURN + SHORT_AND_LONG_DEBT + ReD +
    MARKETCAPITALIZATION + MARKETBOOKVALUE,
  data = Database
)
##### Calcolo del Variance Inflation Factor (VIF) #####
# Il VIF identifica la multicollinearità tra le variabili indipendenti.
vif_values <- vif(lm_model)
# Visualizza i valori di VIF
print(vif_values)
# Variabili con VIF superiore alla soglia di 5
high_vif <- vif_values[vif_values > 10]
print(high_vif)
#togliamo sales_rev_turn
# Calcolare il VIF
lm_model <- lm(
  ROA ~ ROA_lag + Year_MA + Year_Covid +
    TOT_ASSET + SHORT_AND_LONG_DEBT + ReD +
    MARKETCAPITALIZATION + MARKETBOOKVALUE,
  data = Database
)
vif(lm_model)

#analisi panel data
##### Modello ROA #####
model_roa <- plm(
  ROA ~ ROA_lag + Year_MA + Year_Covid +
    TOT_ASSET + SHORT_AND_LONG_DEBT + ReD +
    MARKETCAPITALIZATION + MARKETBOOKVALUE,
  data = Database,
  index = c("Ticker", "Year"),  # Indici per il panel
  model = "within",  # Effetti fissi
  effect = "individual"  # Effetti fissi individuali
)

#summary(model_roa)

# Modello a effetti casuali per ROA
model_roa_random <- plm(
  ROA ~ ROA_lag + Year_MA + Year_Covid +
    TOT_ASSET + SHORT_AND_LONG_DEBT + ReD +
    MARKETCAPITALIZATION + MARKETBOOKVALUE,,
  data = Database,
  index = c("Ticker", "Year"),
  model = "random"
)

#summary(model_roa_random)

##### Modello ROE #####
model_roe <- plm(
  ROE ~ ROE_lag + Year_MA + Year_Covid +
    TOT_ASSET + SHORT_AND_LONG_DEBT + ReD +
    MARKETCAPITALIZATION + MARKETBOOKVALUE,
  data = Database,
  index = c("Ticker", "Year"),
  model = "within",
  effect = "individual"
)

#summary(model_roe)

# Modello a effetti casuali per ROE
model_roe_random <- plm(
  ROE ~ ROE_lag + Year_MA + Year_Covid +
    TOT_ASSET + SHORT_AND_LONG_DEBT + ReD +
    MARKETCAPITALIZATION + MARKETBOOKVALUE,
  data = Database,
  index = c("Ticker", "Year"),
  model = "random"
)

#summary(model_roe_random)

##### Modello EBITDA #####
model_ebitda <- plm(
  EBITDA ~ EBITDA_lag + Year_MA + Year_Covid +
    TOT_ASSET + SHORT_AND_LONG_DEBT + ReD +
    MARKETCAPITALIZATION + MARKETBOOKVALUE,
  data = Database,
  index = c("Ticker", "Year"),
  model = "within",
  effect = "individual"
)

#summary(model_ebitda)

# Modello a effetti casuali per EBITDA
model_ebitda_random <- plm(
  EBITDA ~ EBITDA_lag + Year_MA + Year_Covid +
    TOT_ASSET + SHORT_AND_LONG_DEBT + ReD +
    MARKETCAPITALIZATION + MARKETBOOKVALUE,
  data = Database,
  index = c("Ticker", "Year"),
  model = "random"
)

#summary(model_ebitda_random)

##### Modello TOBINQ #####
model_tobinq <- plm(
  TOBINQ ~ TOBINQ_lag + Year_MA + Year_Covid +
    TOT_ASSET + SHORT_AND_LONG_DEBT + ReD +
    MARKETCAPITALIZATION + MARKETBOOKVALUE,
  data = Database,
  index = c("Ticker", "Year"),
  model = "within",
  effect = "individual"
)

#summary(model_tobinq)

# Modello a effetti casuali per TOBINQ
model_tobinq_random <- plm(
  TOBINQ ~ TOBINQ_lag + Year_MA + Year_Covid +
    TOT_ASSET + SHORT_AND_LONG_DEBT + ReD +
    MARKETCAPITALIZATION + MARKETBOOKVALUE,
  data = Database,
  index = c("Ticker", "Year"),
  model = "random"
)

#summary(model_tobinq_random)

##### Test di Hausman #####
# Esegue i test di Hausman
hausman_roa <- phtest(model_roa, model_roa_random)
hausman_roe <- phtest(model_roe, model_roe_random)
hausman_ebitda <- phtest(model_ebitda, model_ebitda_random)
hausman_tobinq <- phtest(model_tobinq, model_tobinq_random)

# Crea una tabella con i risultati
hausman_results <- data.frame(
  Modello = c("ROA", "ROE", "EBITDA", "TOBINQ"),
  Chi_Quadrato = c(
    round(hausman_roa$statistic, 3),
    round(hausman_roe$statistic, 3),
    round(hausman_ebitda$statistic, 3),
    round(hausman_tobinq$statistic, 3)
  ),
  p_value = c(
    sprintf("%.3f", round(hausman_roa$p.value, 3)),
    sprintf("%.3f", round(hausman_roe$p.value, 3)),
    sprintf("%.3f", round(hausman_ebitda$p.value, 3)),
    sprintf("%.3f", round(hausman_tobinq$p.value, 3))
  ),
  Decisione = c(
    ifelse(hausman_roa$p.value < 0.05, "Effetti Fissi", "Effetti Casuali"),
    ifelse(hausman_roe$p.value < 0.05, "Effetti Fissi", "Effetti Casuali"),
    ifelse(hausman_ebitda$p.value < 0.05, "Effetti Fissi", "Effetti Casuali"),
    ifelse(hausman_tobinq$p.value < 0.05, "Effetti Fissi", "Effetti Casuali")
  )
)

# Mostra la tabella con knitr
kable(hausman_results, caption = "Risultati del Test di Hausman")

# Tabella riassuntiva con stargazer

stargazer(
  model_roa, model_roe, model_ebitda, model_tobinq,
  type = "text",
  title = "Summary of Fixed Effects Models",
  summary.logical = FALSE
)

##### Modello ROA con Cluster Robust Standard Errors #####
# Calcolo della matrice di varianza-covarianza robusta per il modello ROA
vcov_cluster_roa <- vcovHC(model_roa, type = "HC1",cluster = "group")
# Riassunto del modello ROA con errori robusti
model_roa_robusti <- coeftest(model_roa, vcov = vcov_cluster_roa)
print(model_roa_robusti)

##### Modello ROE con Cluster Robust Standard Errors #####
# Calcolo della matrice di varianza-covarianza robusta per il modello ROE
vcov_cluster_roe <- vcovHC(model_roe, type = "HC1",cluster = "group")
# Riassunto del modello ROE con errori robusti
model_roe_robusti <- coeftest(model_roe, vcov = vcov_cluster_roe)
print(model_roe_robusti)

##### Modello EBITDA con Cluster Robust Standard Errors #####
# Calcolo della matrice di varianza-covarianza robusta per il modello EBITDA
vcov_cluster_ebitda <- vcovHC(model_ebitda, type = "HC1",cluster = "group")
# Riassunto del modello EBITDA con errori robusti
model_ebitda_robusti <- coeftest(model_ebitda, vcov = vcov_cluster_ebitda)
print(model_ebitda_robusti)

##### Modello TOBINQ con Cluster Robust Standard Errors #####
# Calcolo della matrice di varianza-covarianza robusta per il modello TOBINQ
vcov_cluster_tobinq <- vcovHC(model_tobinq, type = "HC1",cluster = "group")
# Riassunto del modello TOBINQ con errori robusti
model_tobinq_robusti <- coeftest(model_tobinq, vcov = vcov_cluster_tobinq)
print(model_tobinq_robusti)

# Estrarre errori standard e p-value per ciascun modello
se_roa <- sqrt(diag(vcov_cluster_roa))
se_roe <- sqrt(diag(vcov_cluster_roe))
se_ebitda <- sqrt(diag(vcov_cluster_ebitda))
se_tobinq <- sqrt(diag(vcov_cluster_tobinq))

pval_roa <- model_roa_robusti[, 4]  # P-value del modello ROA
pval_roe <- model_roe_robusti[, 4]  # P-value del modello ROE
pval_ebitda <- model_ebitda_robusti[, 4]  # P-value del modello EBITDA
pval_tobinq <- model_tobinq_robusti[, 4]  # P-value del modello TOBINQ

# Creazione della tabella con `stargazer`
stargazer(
  model_roa, model_roe, model_ebitda, model_tobinq,
  type = "text",
  title = "Summary of Fixed Effects Models with Robust Standard Errors",
  se = list(se_roa, se_roe, se_ebitda, se_tobinq),  # Aggiunge gli errori standard robusti
  p = list(pval_roa, pval_roe, pval_ebitda, pval_tobinq),  # Aggiunge i p-value robusti
  summary.logical = FALSE
)


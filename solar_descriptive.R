# 都道府県別の一戸建ての太陽光発電設備・日照時間・持ち家率の記述統計
# RStudioでこのファイルを開き、Sourceを押して実行する。
# 作業フォルダの solar_descriptive_results にCSVと図を保存する。
# 図はRStudioの「Plots」にも順に表示され、矢印で前の図に戻れる。

# 1. 元データを取得する -----------------------------------------------------
# 初回はインターネットに接続する。次回からは保存済みのExcelを再利用する。
if (!requireNamespace("readxl", quietly = TRUE)) {
  install.packages("readxl", repos = "https://cloud.r-project.org")
}
output_dir <- file.path(getwd(), "solar_descriptive_results")
raw_dir <- file.path(output_dir, "raw")
dir.create(raw_dir, recursive = TRUE, showWarnings = FALSE)
options(timeout = max(300, getOption("timeout")))

download_excel <- function(url, filename) {
  path <- file.path(raw_dir, filename)
  if (!file.exists(path)) {
    temp_path <- tempfile(tmpdir = raw_dir, fileext = ".xlsx")
    on.exit(unlink(temp_path))
    download.file(url, temp_path, mode = "wb")
    readxl::excel_sheets(temp_path)
    if (!file.rename(temp_path, path)) stop("Excelファイルを保存できません。")
  }
  path
}

# 住宅・土地統計調査（2023年）表29-1、日本統計年鑑（第75回）表1-10。
housing_url <- paste0("https://www.e-stat.go.jp/stat-search/",
                      "file-download?statInfId=000040209890&fileKind=0")
weather_url <- paste0("https://www.stat.go.jp/data/nenkan/",
                      "75nenkan/zuhyou/y750110000.xlsx")
housing_file <- download_excel(housing_url, "housing.xlsx")
weather_file <- download_excel(weather_url, "sunshine.xlsx")

read_cells <- function(path, sheet, ...) {
  readxl::read_excel(path, sheet = sheet, ..., col_names = FALSE,
                     col_types = "text", .name_repair = "minimal")
}

save_csv <- function(data, filename) {
  write.csv(data, file.path(output_dir, filename),
            row.names = FALSE, fileEncoding = "UTF-8")
}

# 2. 1行を1都道府県にそろえ、3つの分析変数を作る --------------------------
# 住宅表は「あり／なし」を設備ごとに横に並べている。G列は全住宅数、
# J列は太陽光発電機器がある住宅数。列見出しを照合してから取り出す。
housing_headers <- read_cells(housing_file, "e029_1", range = "G7:J7")
stopifnot(housing_headers[[1]] == "00_総数",
          housing_headers[[4]] == "21_太陽光を利用した発電機器_あり")
housing_sheet <- read_cells(housing_file, "e029_1", skip = 9)
housing_rows <- data.frame(
  region = housing_sheet[[2]],          # B列 地域区分（5桁コード_名称）
  dwelling_type = housing_sheet[[3]],   # C列 住宅の種類
  tenure = housing_sheet[[4]],          # D列 住宅の所有の関係
  building_type = housing_sheet[[5]],   # E列 住宅の建て方
  structure = housing_sheet[[6]],       # F列 建物の構造
  dwellings = housing_sheet[[7]],       # G列 総数（戸）
  solar_dwellings = housing_sheet[[10]] # J列 太陽光発電機器あり（戸）
)

# 全国・大都市を除く。住宅の種類・建物の構造は総数、建て方は一戸建て。
# その中から、所有の関係が「総数」と「持ち家」の行を別々に選ぶ。
detached_rows <- subset(
  housing_rows,
  grepl("^[0-9]{2}000_", region) & !startsWith(region, "00000") &
    dwelling_type == "0_総数" & building_type == "1_一戸建" & structure == "0_総数"
)
totals <- subset(detached_rows, tenure == "0_総数")
owners <- subset(detached_rows, tenure == "1_持ち家")
stopifnot(nrow(totals) == 47, nrow(owners) == 47,
          !anyDuplicated(totals$region), !anyDuplicated(owners$region),
          setequal(totals$region, owners$region))

housing <- data.frame(
  code = as.integer(substr(totals$region, 1, 2)),
  prefecture = sub("^[0-9]+_", "", totals$region),
  detached = as.numeric(totals$dwellings),
  solar = as.numeric(totals$solar_dwellings),
  owner = as.numeric(owners$dwellings[match(totals$region, owners$region)])
)

# 気象表はA列の1～47が都道府県順、B列が観測地点、R列が年間日照時間。
# 平年値は1991～2020年。地点名も残し、どの観測値を使ったか確認できるようにする。
weather_header <- read_cells(weather_file, "y0110000", range = "R3:R3")
stopifnot(grepl("年間日照時間", weather_header[[1]], fixed = TRUE))
weather_sheet <- read_cells(weather_file, "y0110000", range = "A11:R57")
weather <- data.frame(
  code = as.integer(weather_sheet[[1]]),
  station = weather_sheet[[2]],
  hours = as.numeric(weather_sheet[[18]])
)
stopifnot(identical(weather$code, 1:47), setequal(housing$code, 1:47))
prefecture_data <- merge(housing, weather, by = "code")
stopifnot(nrow(prefecture_data) == 47,
          !anyNA(prefecture_data$detached), all(prefecture_data$detached > 0))

# どちらの率も分母はその都道府県の一戸建て総数（戸）。
prefecture_data$solar_pct <- 100 * prefecture_data$solar / prefecture_data$detached
prefecture_data$owner_pct <- 100 * prefecture_data$owner / prefecture_data$detached
variable_labels <- c(solar_pct = "太陽光発電設備の設置率（％）",
                     hours = "年間日照時間（時間）",
                     owner_pct = "一戸建ての持ち家率（％）")
variables <- names(variable_labels)

# 3. 記述統計を計算し、欠損・範囲外の値・外れ値候補を点検する ----------
# 有効な都道府県をそれぞれ1件と数える。平均は都道府県を等しく重み付けし、
# sd() の標準偏差は分母に N−1 を使う。欠損数は変数別に出す。
summarize_variable <- function(variable) {
  values <- prefecture_data[[variable]]
  valid <- values[!is.na(values)]
  data.frame(
    variable = variable, N = length(valid), missing = sum(is.na(values)),
    mean = mean(valid), sd = sd(valid), min = min(valid),
    median = median(valid), max = max(valid)
  )
}
summary_table <- do.call(rbind, lapply(variables, summarize_variable))
print(summary_table)
save_csv(summary_table, "summary.csv")

# 都道府県コードの重複、分母ゼロ、割合の0～100％外、日照時間の点検。
# 年間日照時間は、正の値で365日×24時間以下かを点検する。
range_checks <- with(prefecture_data, data.frame(
  duplicated_code = sum(duplicated(code)),
  zero_denominator = sum(detached == 0),
  bad_solar = sum(solar_pct < 0 | solar_pct > 100, na.rm = TRUE),
  bad_hours = sum(hours <= 0 | hours > 365 * 24, na.rm = TRUE),
  bad_owner = sum(owner_pct < 0 | owner_pct > 100, na.rm = TRUE)
))
save_csv(range_checks, "checks.csv")

# Q1・Q3はR標準の補間法（type = 7）で求める。IQR = Q3 − Q1。
# 範囲外は原表を点検するための候補として記録し、集計からは除かない。
outlier_limits <- list()
for (variable in variables) {
  values <- prefecture_data[[variable]]
  quartiles <- quantile(values, c(0.25, 0.75), na.rm = TRUE, type = 7, names = FALSE)
  iqr <- quartiles[2] - quartiles[1]
  lower <- quartiles[1] - 1.5 * iqr
  upper <- quartiles[2] + 1.5 * iqr
  is_outlier <- values < lower | values > upper
  prefecture_data[[paste0("outlier_", variable)]] <- is_outlier
  outlier_limits[[variable]] <- data.frame(
    variable = variable, q1 = quartiles[1], q3 = quartiles[2], iqr = iqr,
    lower = lower, upper = upper, n_out = sum(is_outlier, na.rm = TRUE)
  )
}
save_csv(do.call(rbind, outlier_limits), "outlier_limits.csv")
save_csv(prefecture_data, "prefecture_data.csv")

# 4. ヒストグラムを表示・保存し、階級別の度数もCSVに残す -------------------
# 棒の高さと棒の上の数値は都道府県数。階級は「下限以上、上限未満」。
breaks_by_variable <- list(solar_pct = seq(2, 16, 2),
                           hours = seq(1500, 2300, 100),
                           owner_pct = seq(84, 98, 2))

draw_histogram <- function(histogram, label) {
  par(mar = c(3.1, 3.6, 0.8, 0.5), mgp = c(1.95, 0.55, 0))
  plot(histogram, freq = TRUE, col = "#357779", border = "white",
       main = "", xlab = label, ylab = "都道府県数", xaxt = "n",
       xaxs = "i", ylim = c(0, max(histogram$counts) * 1.22))
  axis(1, at = histogram$breaks)
  text(histogram$mids, histogram$counts, labels = histogram$counts, pos = 3, cex = 0.85)
}

save_histogram <- function(histogram, label, path) {
  png(path, width = 1500, height = 500, res = 180)
  on.exit(dev.off())
  draw_histogram(histogram, label)
}

frequency_tables <- list()
for (figure_number in seq_along(variables)) {
  variable <- variables[figure_number]
  values <- na.omit(prefecture_data[[variable]])
  breaks <- breaks_by_variable[[variable]]
  stopifnot(all(values >= min(breaks) & values < max(breaks)))
  histogram <- hist(values, breaks = breaks, right = FALSE, plot = FALSE)
  frequency_tables[[figure_number]] <- data.frame(
    variable = variable, lower = head(breaks, -1), upper = tail(breaks, -1),
    count = histogram$counts, percent = 100 * histogram$counts / length(values)
  )
  png_path <- file.path(output_dir, paste0("figure", figure_number, ".png"))
  save_histogram(histogram, variable_labels[[variable]], png_path)
  if (interactive()) draw_histogram(histogram, variable_labels[[variable]])
}
save_csv(do.call(rbind, frequency_tables), "frequencies.csv")
message("保存先：", normalizePath(output_dir))

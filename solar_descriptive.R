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

# 5. 神奈川県：横浜の観測値と、一戸建て世帯の分布で重み付けした日照時間 --------
# 2020年国勢調査の県別500mメッシュ（一戸建てに住む一般世帯数）を、
# 1991～2020年の1kmメッシュ日照時間平年値に対応させる。
# 使用資料：
# https://www.e-stat.go.jp/gis/statmap-search （統計表T001183、神奈川県）
# https://nlftp.mlit.go.jp/ksj/gml/datalist/KsjTmplt-G02-v3_0.html
# https://www.data.jma.go.jp/yokohama/shosai/03-about/01-sosiki/
if (!requireNamespace("foreign", quietly = TRUE)) {
  install.packages("foreign", repos = "https://cloud.r-project.org")
}

download_archive <- function(url, filename) {
  path <- file.path(raw_dir, filename)
  if (!file.exists(path)) {
    temp_path <- tempfile(tmpdir = raw_dir, fileext = ".zip")
    on.exit(unlink(temp_path))
    download.file(url, temp_path, mode = "wb")
    stopifnot(nrow(unzip(temp_path, list = TRUE)) > 0)
    if (!file.rename(temp_path, path)) stop("ZIPファイルを保存できません。")
  }
  path
}

# 表の冒頭には英数字の列名の次に日本語見出しがある。まず数値列の意味を確認する。
# KEY_CODE は9桁の500mメッシュコード。上8桁が親の1kmメッシュコードとなる。
census_url <- paste0("https://www.e-stat.go.jp/gis/statmap-search/data?",
                     "statsId=T001183&code=14&downloadType=2")
census_zip <- download_archive(census_url, "T001183_14.zip")
census_name <- "tblT001183H14.txt"
census_path <- unzip(census_zip, files = census_name, exdir = tempdir())
census_rows <- read.csv(census_path, colClasses = "character", fileEncoding = "CP932",
                        na.strings = character(), stringsAsFactors = FALSE)
stopifnot(grepl("一戸建世帯数", census_rows$T001183007[1], fixed = TRUE))
census_rows <- census_rows[-1, ]
stopifnot(all(grepl("^[0-9]{8}[1-4]$", census_rows$KEY_CODE)),
          !anyDuplicated(census_rows$KEY_CODE),
          all(census_rows$HTKSYORI %in% c("0", "1", "2")))

# 区分0は通常、1は合算先、2は秘匿して別メッシュに合算した行。
# 秘匿元の「*」は0世帯を意味しない。既に合算先に含まれるため、足すのは0・1の行だけ。
# 秘匿元と合算先が異なる1km区画なら、合算先の日照を割り当てる近似になる。
is_suppressed <- census_rows$HTKSYORI == "2"
stopifnot(all(census_rows$T001183007[is_suppressed] == "*"),
          all(census_rows$HTKSAKI[is_suppressed] %in%
                census_rows$KEY_CODE[census_rows$HTKSYORI == "1"]))
published <- census_rows[!is_suppressed, ]
stopifnot(all(grepl("^[0-9]+$", published$T001183007)))
reported_households <- as.numeric(published$T001183007)
weights_1km <- aggregate(list(households = reported_households),
                         list(mesh = substr(published$KEY_CODE, 1, 8)), sum)
# 世帯数が0の区画は平均に寄与しない。県境付近も、県別に公表された世帯数を使用する。
weights_1km <- subset(weights_1km, households > 0)

# G02_001：1kmメッシュ番号、G02_071：年間日照時間（0.1時間単位）。
# 県に必要な1次メッシュだけを取得する。近傍探索用に、各タイルの県外部分も読み取る。
read_weather_tile <- function(tile) {
  name <- paste0("G02-22_", tile, "-jgd_GML.zip")
  url <- paste0("https://nlftp.mlit.go.jp/ksj/gml/data/G02/G02-22/", name)
  archive <- download_archive(url, name)
  entries <- unzip(archive, list = TRUE)$Name
  member <- entries[endsWith(tolower(entries), ".dbf")]
  stopifnot(length(member) == 1L)
  dbf_path <- unzip(archive, files = member, exdir = tempdir())
  tab <- foreign::read.dbf(dbf_path, as.is = TRUE)
  stopifnot(all(c("G02_001", "G02_071") %in% names(tab)))
  year_total <- as.numeric(tab$G02_071)
  year_total[year_total == 999999] <- NA_real_  # 製品仕様書の欠測コード
  data.frame(mesh = as.character(tab$G02_001), hours = year_total / 10)
}

tiles <- sort(unique(substr(weights_1km$mesh, 1, 4)))
mesh_weather <- do.call(rbind, lapply(tiles, read_weather_tile))
stopifnot(!anyDuplicated(mesh_weather$mesh),
          all(mesh_weather$hours >= 0 & mesh_weather$hours <= 8760, na.rm = TRUE))
comparison <- merge(weights_1km, mesh_weather, by = "mesh", all.x = TRUE)
matched <- !is.na(comparison$hours)
n_households <- sum(comparison$households)
used_households <- sum(comparison$households[matched])
# 照合できた世帯だけでの平均。分子は世帯数×日照時間の合計。
matched_hours <- weighted.mean(comparison$hours[matched], comparison$households[matched])

# 観測所の公表座標を含む1kmメッシュを求める。3次メッシュは緯度30秒、経度45秒。
# 行・列に直してから1ずつ動かすと、上位の区画をまたぐ隣接メッシュも抽出できる。
row_col_to_mesh <- function(row, col) {
  sprintf("%02d%02d%d%d%d%d", row %/% 80L, col %/% 80L,
          (row %% 80L) %/% 10L, (col %% 80L) %/% 10L, row %% 10L, col %% 10L)
}
mesh_to_row_col <- function(mesh) {
  digits <- as.integer(strsplit(mesh, "", fixed = TRUE)[[1]])
  c(row = (10L * digits[1] + digits[2]) * 80L + digits[5] * 10L + digits[7],
    col = (10L * digits[3] + digits[4]) * 80L + digits[6] * 10L + digits[8])
}
station_lat <- 35 + 26.3 / 60
station_lon <- 139 + 39.1 / 60
station_mesh <- row_col_to_mesh(floor(station_lat * 120), floor((station_lon - 100) * 80))
station_grid_hours <- mesh_weather$hours[match(station_mesh, mesh_weather$mesh)]
station_observed <- subset(prefecture_data, code == 14 & station == "横浜")$hours
stopifnot(length(station_observed) == 1L, is.finite(station_observed),
          is.finite(station_grid_hours))

# 補完法：日照が得られない正の世帯数の区画に、接する最大8区画（斜めを含む）のうち
# 日照のある区画の単純平均を割り当てる。県境や海岸でも気象タイル内の有効な値を使う。
offset <- subset(expand.grid(row = -1:1, col = -1:1), row != 0 | col != 0)
neighbor_records <- data.frame(missing_mesh = character(), neighbor_mesh = character(),
                               hours = numeric())
hours_filled <- hours_low <- hours_high <- comparison$hours
for (i in which(!matched)) {
  rc <- mesh_to_row_col(comparison$mesh[i])
  neighbors <- row_col_to_mesh(rc["row"] + offset$row, rc["col"] + offset$col)
  hours <- mesh_weather$hours[match(neighbors, mesh_weather$mesh)]
  if (all(is.na(hours))) stop("近傍に日照データがありません：", comparison$mesh[i])
  neighbor_records <- rbind(neighbor_records,
    data.frame(missing_mesh = comparison$mesh[i], neighbor_mesh = neighbors, hours = hours))
  hours_filled[i] <- mean(hours, na.rm = TRUE)
  hours_low[i] <- min(hours, na.rm = TRUE)
  hours_high[i] <- max(hours, na.rm = TRUE)
}
all_hours <- weighted.mean(hours_filled, comparison$households)
# 欠測区画に近傍の最小値・最大値を与えた場合の結果も比較する（信頼区間ではない）。
low_hours <- weighted.mean(hours_low, comparison$households)
high_hours <- weighted.mean(hours_high, comparison$households)
stopifnot(low_hours <= all_hours, all_hours <= high_hours,
          !anyNA(hours_filled), sum(reported_households) == n_households)

# 「差」は、横浜の観測値から比較値を引く向きに統一した。
kanagawa_summary <- data.frame(
  measure = c("横浜地方気象台の観測平年値", "横浜地方気象台を含むメッシュ",
              "県内一戸建て世帯の加重平均（近傍平均で補完）"),
  hours = c(station_observed, station_grid_hours, all_hours)
)
kanagawa_summary$observation_minus_measure <- station_observed - kanagawa_summary$hours
kanagawa_coverage <- data.frame(
  published_500m = nrow(published), suppressed_500m = sum(is_suppressed),
  merged_destination_500m = sum(census_rows$HTKSYORI == "1"),
  published_zero_500m = sum(reported_households == 0),
  suppressed_across_1km = sum(substr(census_rows$KEY_CODE[is_suppressed], 1, 8) !=
                               substr(census_rows$HTKSAKI[is_suppressed], 1, 8)),
  positive_1km = nrow(comparison), matched_1km = sum(matched),
  missing_1km = sum(!matched), total_households = n_households,
  matched_households = used_households, imputed_households = n_households - used_households,
  original_coverage_pct = 100 * used_households / n_households,
  matched_only_hours = matched_hours, neighbor_mean_hours = all_hours,
  neighbor_min_hours = low_hours, neighbor_max_hours = high_hours,
  station_mesh = station_mesh, station_mesh_minus_weighted = station_grid_hours - all_hours
)
comparison$filled_hours <- hours_filled
comparison$imputed <- !matched
save_csv(kanagawa_summary, "kanagawa_summary.csv")
save_csv(kanagawa_coverage, "kanagawa_coverage.csv")
save_csv(comparison, "kanagawa_mesh.csv")
save_csv(neighbor_records, "kanagawa_neighbors.csv")
print(kanagawa_summary)
print(kanagawa_coverage)

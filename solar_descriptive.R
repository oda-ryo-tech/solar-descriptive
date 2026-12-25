# 都道府県別の一戸建ての太陽光発電設備・日照時間・持ち家率の記述統計
# RStudioでこのファイルを開き、Sourceを押して実行する。
# 作業フォルダの solar_descriptive_results に全国47都道府県の比較表、記述統計、図を保存する。
# 初回は国勢調査47ファイルと日照171ファイルのZIPを取得する（合わせて約172MB）。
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

# 5. 各都道府県の一戸建世帯数を1km区画に集計する ------------------------
# 2020年国勢調査「住宅の所有及び建て方」T001183（世界測地系JGD2000）。
# 都道府県単位の500mデータでは、県境にかかる区画には当該県の世帯分のみが入る。
# https://www.e-stat.go.jp/help/data-definition-information/downloaddata/T001183.pdf
# https://www.e-stat.go.jp/pdf/gis/teikyo_mesh_chigai.pdf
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

read_prefecture_weights <- function(code) {
  id <- sprintf("%02d", code)
  url <- paste0("https://www.e-stat.go.jp/gis/statmap-search/data?",
                "statsId=T001183&code=", id, "&downloadType=2")
  archive <- download_archive(url, paste0("T001183_", id, ".zip"))
  path <- unzip(archive, files = paste0("tblT001183H", id, ".txt"), exdir = tempdir())
  on.exit(unlink(path))
  cells <- read.csv(path, colClasses = "character", fileEncoding = "CP932",
                    na.strings = character(), stringsAsFactors = FALSE)
  stopifnot(grepl("一戸建世帯数", cells$T001183007[1], fixed = TRUE))
  cells <- cells[-1, ]
  stopifnot(all(grepl("^[0-9]{8}[1-4]$", cells$KEY_CODE)), !anyDuplicated(cells$KEY_CODE),
            all(cells$HTKSYORI %in% c("0", "1", "2")))
  # 秘匿元（2）の世帯は合算先（1）に計上されている。通常（0）と合算先のみ足す。
  secret <- cells$HTKSYORI == "2"
  destination <- cells$HTKSYORI == "1"
  stopifnot(all(cells$T001183007[secret] == "*"),
            all(cells$HTKSAKI[secret] %in% cells$KEY_CODE[destination]),
            all(grepl("^[0-9]+$", cells$T001183007[!secret])))
  households <- as.numeric(cells$T001183007[!secret])
  # 500mコードの上8桁が親の1kmコード。重み0の区画は計算対象から外す。
  weights <- aggregate(list(households = households),
                       list(mesh = substr(cells$KEY_CODE[!secret], 1, 8)), sum)
  weights <- subset(weights, households > 0)
  weights$code <- code
  stopifnot(sum(weights$households) == sum(households))
  coverage <- data.frame(
    code = code, published_500m = sum(!secret), suppressed_500m = sum(secret),
    merged_destination_500m = sum(destination), published_zero_500m = sum(households == 0),
    suppressed_across_1km = sum(substr(cells$KEY_CODE[secret], 1, 8) !=
                                  substr(cells$HTKSAKI[secret], 1, 8))
  )
  list(weights = weights, coverage = coverage)
}
census <- lapply(1:47, read_prefecture_weights)
occupied <- do.call(rbind, lapply(census, "[[", "weights"))
census_coverage <- do.call(rbind, lapply(census, "[[", "coverage"))
stopifnot(!anyDuplicated(occupied[c("code", "mesh")]))

# 6. 全国の1kmメッシュに1991～2020年の日照時間を割り当てる ----------------
# 国土数値情報「平年値メッシュ」2022年度版の全国掲載分。離島・海岸も含む。
# ファイル一覧とZIPを保存し、2回目以降の実行で再利用する。
catalog_url <- "https://nlftp.mlit.go.jp/ksj/gml/datalist/KsjTmplt-G02-2022.html"
catalog_path <- file.path(raw_dir, "G02-22_catalog.html")
if (!file.exists(catalog_path)) {
  catalog_tmp <- tempfile(tmpdir = raw_dir, fileext = ".html")
  download.file(catalog_url, catalog_tmp, mode = "wb")
  if (!file.rename(catalog_tmp, catalog_path)) stop("日照メッシュの一覧を保存できません。")
}
page <- paste(readLines(catalog_path, encoding = "UTF-8", warn = FALSE), collapse = "\n")
pattern <- "G02-22_[0-9]{4}-jgd_GML[.]zip"
zip_names <- sort(unique(regmatches(page, gregexpr(pattern, page))[[1]]))
# 全国版の公表一覧は171ファイル。欠けた一覧から平均を計算しない。
stopifnot(length(zip_names) == 171L)
read_weather_archive <- function(name) {
  url <- paste0("https://nlftp.mlit.go.jp/ksj/gml/data/G02/G02-22/", name)
  archive <- download_archive(url, name)
  entries <- unzip(archive, list = TRUE)$Name
  member <- entries[endsWith(tolower(entries), ".dbf")]
  stopifnot(length(member) == 1L)
  path <- unzip(archive, files = member, exdir = tempdir())
  on.exit(unlink(path))
  cells <- foreign::read.dbf(path, as.is = TRUE)
  stopifnot(all(c("G02_001", "G02_071") %in% names(cells)))
  # G02_001は8桁の1kmコード、G02_071は0.1時間単位の年間日照時間。
  raw_hours <- as.numeric(cells$G02_071)
  raw_hours[raw_hours == 999999] <- NA_real_
  data.frame(mesh = as.character(cells$G02_001), hours = raw_hours / 10)
}
climate <- do.call(rbind, lapply(zip_names, read_weather_archive))
stopifnot(!anyDuplicated(climate$mesh), all(grepl("^[0-9]{8}$", climate$mesh)),
          all(climate$hours >= 0 & climate$hours <= 8760, na.rm = TRUE))
climate <- subset(climate, is.finite(hours))
occupied$hours <- climate$hours[match(occupied$mesh, climate$mesh)]

# メッシュの行・列の間隔は緯度30秒・経度45秒。行・列なら上位区画の境界もまたげる。
mesh_coordinates <- function(mesh) {
  digits <- function(from, to) as.integer(substr(mesh, from, to))
  data.frame(row = digits(1, 2) * 80L + digits(5, 5) * 10L + digits(7, 7),
             col = digits(3, 4) * 80L + digits(6, 6) * 10L + digits(8, 8))
}
row_col_to_mesh <- function(row, col) {
  sprintf("%02d%02d%d%d%d%d", row %/% 80L, col %/% 80L, (row %% 80L) %/% 10L,
          (col %% 80L) %/% 10L, row %% 10L, col %% 10L)
}
# 欠測に接する8区画のうち有効値がある全区画を等しく平均。県境をまたいでも使う。
# 8区画全てに値がない場合のみ、格子上の行差²＋列差²が最小の有効区画を使う。
# 同距離の区画は全て平均する。この距離は格子単位であり、物理的な距離（km）とは区別する。
missing_mesh <- sort(unique(occupied$mesh[is.na(occupied$hours)]))
centers <- mesh_coordinates(missing_mesh)
offset <- subset(expand.grid(dr = -1:1, dc = -1:1), dr != 0 | dc != 0)
climate_xy <- mesh_coordinates(climate$mesh)
empty_neighborhood <- data.frame(missing_mesh = character(), neighbor_mesh = character(),
                                 hours = numeric(), grid_distance = numeric(), method = character())
# 全国の欠測に対する8近傍を一括で照合する。
neighbors <- expand.grid(center = seq_along(missing_mesh), offset_id = seq_len(nrow(offset)))
dr <- offset$dr[neighbors$offset_id]
dc <- offset$dc[neighbors$offset_id]
neighbors$missing_mesh <- missing_mesh[neighbors$center]
neighbors$neighbor_mesh <- row_col_to_mesh(centers$row[neighbors$center] + dr,
                                          centers$col[neighbors$center] + dc)
neighbors$hours <- climate$hours[match(neighbors$neighbor_mesh, climate$mesh)]
neighbors$grid_distance <- sqrt(dr^2 + dc^2)
neighbors$method <- rep("adjacent_8", nrow(neighbors))
candidates <- neighbors[names(empty_neighborhood)]
no_immediate <- setdiff(missing_mesh, candidates$missing_mesh[is.finite(candidates$hours)])
for (key in no_immediate) {
  center <- mesh_coordinates(key)
  squared <- (climate_xy$row - center$row)^2 + (climate_xy$col - center$col)^2
  nearest <- which(squared == min(squared))
  candidates <- rbind(candidates, data.frame(
    missing_mesh = key, neighbor_mesh = climate$mesh[nearest],
    hours = climate$hours[nearest], grid_distance = sqrt(squared[nearest]), method = "nearest_grid"
  ))
}
donors <- subset(candidates, is.finite(hours))
imputations <- data.frame(mesh = missing_mesh, filled = NA_real_, low = NA_real_,
                          high = NA_real_, n_donors = NA_integer_, max_grid_distance = NA_real_,
                          method = NA_character_)
for (i in seq_along(missing_mesh)) {
  used <- donors[donors$missing_mesh == missing_mesh[i], ]
  stopifnot(nrow(used) >= 1L, length(unique(used$method)) == 1L)
  imputations[i, -1] <- list(mean(used$hours), min(used$hours), max(used$hours),
                             nrow(used), max(used$grid_distance), used$method[1])
}
occupied$imputed <- is.na(occupied$hours)
occupied$filled_hours <- occupied$low_hours <- occupied$high_hours <- occupied$hours
which_fill <- which(occupied$imputed)
idx <- match(occupied$mesh[which_fill], imputations$mesh)
occupied$filled_hours[which_fill] <- imputations$filled[idx]
occupied$low_hours[which_fill] <- imputations$low[idx]
occupied$high_hours[which_fill] <- imputations$high[idx]
stopifnot(all(is.finite(occupied$filled_hours)), all(occupied$low_hours <= occupied$filled_hours),
          all(occupied$filled_hours <= occupied$high_hours))

# 7. 各県の加重平均と代表観測地点との差を求める ---------------------------
# 年日照時間の加重平均 ＝ Σ（1km区画の年日照時間 × その区画の一戸建世帯数）
#                      ÷ 県内の全一戸建世帯数
# 代表地点の観測平年値から県加重平均を引く。正なら代表地点が長く、負なら短い。
summarize_prefecture <- function(cells) {
  observed <- !cells$imputed
  total <- sum(cells$households)
  covered <- sum(cells$households[observed])
  stopifnot(covered > 0)
  data.frame(
    code = cells$code[1], positive_1km = nrow(cells), matched_1km = sum(observed),
    missing_1km = sum(!observed), total_households = total, matched_households = covered,
    imputed_households = total - covered, original_coverage_pct = 100 * covered / total,
    matched_only_hours = weighted.mean(cells$hours[observed], cells$households[observed]),
    weighted_hours = weighted.mean(cells$filled_hours, cells$households),
    neighbor_min_hours = weighted.mean(cells$low_hours, cells$households),
    neighbor_max_hours = weighted.mean(cells$high_hours, cells$households)
  )
}
by_pref <- do.call(rbind, lapply(split(occupied, occupied$code), summarize_prefecture))
stations <- prefecture_data[c("code", "prefecture", "station", "hours")]
names(stations)[4] <- "station_hours"
results <- merge(merge(stations, by_pref, by = "code"), census_coverage, by = "code")
results$difference_hours <- results$station_hours - results$weighted_hours
results$matched_only_difference <- results$station_hours - results$matched_only_hours
results$abs_rank <- rank(-abs(results$difference_hours), ties.method = "min")
results$direction <- ifelse(results$difference_hours > 0, "長め",
                            ifelse(results$difference_hours < 0, "短め", "同じ"))
stopifnot(identical(results$code, 1:47), all(is.finite(results$difference_hours)))
save_csv(results, "national_sunshine.csv")
# Excelから直接開けるよう、閲覧用の表にはUTF-8のBOMを付ける。
# 順位・差は丸める前に計算済み。閲覧用の時間は小数第3位まで、上のCSVには元の桁を残す。
readable <- data.frame(
  "都道府県名" = results$prefecture, "代表観測地点" = results$station,
  "代表地点の観測平年値（時間）" = results$station_hours,
  "一戸建世帯数で重み付けした県平均（時間）" = round(results$weighted_hours, 3),
  "代表地点－県加重平均（時間）" = round(results$difference_hours, 3),
  "絶対差の全国順位" = results$abs_rank, "一戸建世帯数" = results$total_households,
  "日照を補完した世帯数" = results$imputed_households,
  "補完なしの県加重平均（時間）" = round(results$matched_only_hours, 3),
  check.names = FALSE
)
write_csv_with_bom <- function(data, path) {
  tmp <- tempfile(fileext = ".csv")
  on.exit(unlink(tmp))
  write.csv(data, tmp, row.names = FALSE, fileEncoding = "UTF-8")
  con <- file(path, open = "wb")
  on.exit(close(con), add = TRUE)
  writeBin(as.raw(c(239, 187, 191)), con)
  writeBin(readBin(tmp, "raw", n = file.size(tmp)), con)
}
write_csv_with_bom(readable, file.path(output_dir, "都道府県別日照時間.csv"))
# 判定・順位は表示用に丸める前の値で決める。以下の度数では各県の重みは同じ。
diffs <- results$difference_hours
complete_only <- results$matched_only_difference
overview <- data.frame(
  n_prefectures = length(diffs), longer = sum(diffs > 0), shorter = sum(diffs < 0),
  equal = sum(diffs == 0), longer_pct = 100 * mean(diffs > 0),
  mean_difference = mean(diffs), median_difference = median(diffs),
  mean_absolute_difference = mean(abs(diffs)), median_absolute_difference = median(abs(diffs)),
  longer_matched_only = sum(complete_only > 0),
  direction_changed_by_imputation = sum(sign(complete_only) != sign(diffs)),
  max_imputation_effect_hours = max(abs(complete_only - diffs)),
  total_households = sum(results$total_households), imputed_households = sum(results$imputed_households)
)
save_csv(overview, "national_sunshine_summary.csv")
missing_cells <- merge(occupied[which_fill, c("code", "mesh", "households")],
                       imputations, by = "mesh")
save_csv(missing_cells[order(missing_cells$code, missing_cells$mesh), ], "national_imputations.csv")
print(overview)
print(results[order(results$abs_rank), c("prefecture", "station", "station_hours",
                                        "weighted_hours", "difference_hours")], row.names = FALSE)

# 8. 神奈川県の検証表を出力する -------------------------------------------
# 横浜地方気象台公表位置（北緯35度26.3分、東経139度39.1分）が入る1km区画。
# https://www.data.jma.go.jp/yokohama/shosai/03-about/01-sosiki/
station_mesh <- row_col_to_mesh(floor((35 + 26.3 / 60) * 120), floor((139 + 39.1 / 60 - 100) * 80))
station_grid_hours <- climate$hours[match(station_mesh, climate$mesh)]
kanagawa <- subset(results, code == 14)
stopifnot(kanagawa$station == "横浜", is.finite(station_grid_hours))
kanagawa_summary <- data.frame(
  measure = c("横浜地方気象台の観測平年値", "横浜地方気象台を含むメッシュ",
              "県内一戸建て世帯の加重平均（近傍平均で補完）"),
  hours = c(kanagawa$station_hours, station_grid_hours, kanagawa$weighted_hours)
)
kanagawa_summary$observation_minus_measure <- kanagawa$station_hours - kanagawa_summary$hours
kanagawa_coverage <- kanagawa[c("published_500m", "suppressed_500m", "merged_destination_500m",
  "published_zero_500m", "suppressed_across_1km", "positive_1km", "matched_1km", "missing_1km",
  "total_households", "matched_households", "imputed_households", "original_coverage_pct",
  "matched_only_hours", "weighted_hours", "neighbor_min_hours", "neighbor_max_hours")]
names(kanagawa_coverage)[names(kanagawa_coverage) == "weighted_hours"] <- "neighbor_mean_hours"
kanagawa_coverage$station_mesh <- station_mesh
kanagawa_coverage$station_mesh_minus_weighted <- station_grid_hours - kanagawa$weighted_hours
kg_cells <- subset(occupied, code == 14, select = c(mesh, households, hours, filled_hours, imputed))
kg_neighbors <- subset(candidates, missing_mesh %in% kg_cells$mesh[kg_cells$imputed],
                       select = c(missing_mesh, neighbor_mesh, hours))
save_csv(kanagawa_summary, "kanagawa_summary.csv")
save_csv(kanagawa_coverage, "kanagawa_coverage.csv")
save_csv(kg_cells, "kanagawa_mesh.csv")
save_csv(kg_neighbors, "kanagawa_neighbors.csv")
message("全国47都道府県の集計と神奈川県の検証を保存しました：", normalizePath(output_dir))

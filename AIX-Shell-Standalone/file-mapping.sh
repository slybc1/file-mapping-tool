#!/bin/sh
# File Mapping Tool for AIX. Run with sh. All mapping logic is in this file.
version='File Mapping Tool v1.9 (AIX standalone Shell)'
case ${1-} in
    --version|-V) printf '%s\n' "$version"; exit 0 ;;
esac
umask 077
LC_ALL=C
export LC_ALL
unset CDPATH ZIP ZIPOPT UNZIP UNZIPOPT
unset FM_PROGRESS
# AIX Toolbox commands, when installed, may not be on the login PATH.
PATH=$PATH:/opt/freeware/bin
export PATH
tab=$(printf '\t')
cr=$(printf '\r')
nl='
'
usage() {
    printf '%s\n' "$version"
    cat <<'HELP'
Usage: sh file-mapping.sh [check | preview | apply | report] [options]
  --version Print the release version and exit.
  check     Check paths and commands. Test matching and Excel support on sample data.
  preview   Write a review workbook for input rows and source files. No transfers.
  apply     Scan again, archive matching attachments and create reports.
  report    Rebuild reports from the original table and --log. No transfers.
  --log FILE            original *_log.csv (required for report only)
  --legacy-file-date    report only: use FILE_CREATE_DATETIME for pre-v1.8 logs
  --excel FILE          map.xlsx, or map.csv if map.xlsx is absent
  --source DIR          ../test1, including subdirectories
  --target DIR          ../testresult, outside source
  --temp-dir DIR        existing writable directory outside source
  --result FILE         new .xlsx or .csv path outside source (also for preview)
  --sheet NAME          XLSX only, first worksheet by default
  --file-column COLUMN  server filename header or Excel letter, e.g. R
  --id-column COLUMN    identifier header or letter if CTX_ID is absent
Paths in mapping.config are relative to the script. Older mapping.conf is supported.
Grouped archives use BUSINESS_CREATE_DATETIME / GC_CTX_TYPE_CD / identifier.
An empty business date uses NULL_DATE. Only matching files create folders.
Command-line paths are relative to the current directory.
Workspace priority: --temp-dir, TEMP_DIR in config, TMPDIR, script directory.
HEARTBEAT_SECONDS in config: 30 by default, 1-3600 to change, 0 for stages only.
XLSX input needs unzip. XLSX output needs zip. CSV uses standard commands.
Preview creates one .xlsx when zip is available. With CSV output it creates
two files: the selected .csv and a companion ending in _source_files.csv.
HELP
}

die() {
    printf '%s\n' "$2" >&2
    exit "$1"
}

has() { command -v "$1" >/dev/null 2>&1; }
exists() { [ -e "$1" ] || [ -L "$1" ]; }
check_path() {
    case $1 in
        ''|*"$tab"*|*"$cr"*|*"$nl"*) die 2 'Use nonempty paths without tabs or line breaks.' ;;
    esac
}

# Reject control characters before command substitution can strip a trailing
# newline from a physical path reached through a directory link.
physical_dir() (
    cd -P "$1" || exit 1
    directory=$(pwd -P && printf '.') || exit 1
    directory=${directory%.}
    directory=${directory%"$nl"}
    check_path "$directory"
    printf '%s\n' "$directory"
)

# Resolve existing ancestors physically, even if the last directories are new.
future_dir() (
    path=$1
    suffix=
    while [ ! -d "$path" ]; do
        exists "$path" && exit 1
        leaf=${path##*/}
        case $leaf in
            ..) exit 1 ;;
            ''|.) ;;
            *) suffix=/$leaf$suffix ;;
        esac
        path=${path%/*}
        [ -n "$path" ] || path=/
    done
    base=$(physical_dir "$path") || exit 1
    if [ "$base" = / ] && [ -n "$suffix" ]; then base=; fi
    printf '%s\n' "$base$suffix"
)

check_path "$0"
script_dir=$(physical_dir "$(dirname "$0")") || exit 1
script_path=$script_dir/${0##*/}
here=$(physical_dir .) || exit 1
mode=preview
case ${1-} in
    help|-h|--help) usage; exit 0 ;;
    check|preview|apply|report) mode=$1; shift ;;
    ''|--*) ;;
    *) die 2 'Unknown command. Run sh file-mapping.sh --help.' ;;
esac
excel=map.xlsx
if [ ! -f "$script_dir/map.xlsx" ] && [ -f "$script_dir/map.csv" ]; then excel=map.csv; fi
source_dir=../test1
target=../testresult
sheet=
file_column=
id_column=
result=
history_log=
legacy_file_date=no
work_root=
heartbeat_seconds=30
legacy_config=$script_dir/mapping.conf
config=$script_dir/mapping.config
if [ ! -f "$config" ]; then
    config=$legacy_config
elif [ -f "$legacy_config" ]; then
    printf '%s\n' 'Using mapping.config. The older mapping.conf is ignored.' >&2
fi
if [ -f "$config" ]; then
    [ -r "$config" ] || die 1 "Cannot read $config"
    bom=$(printf '\357\273\277')
    while IFS= read -r setting || [ -n "$setting" ]; do
        setting=${setting#"$bom"}
        setting=${setting%"$cr"}
        case $setting in
            ''|'#'*|JAVA_CMD=*) ;;
            EXCEL=) ;;  # Empty selects map.xlsx, or map.csv if Excel is absent.
            EXCEL=*) excel=${setting#*=} ;;
            SOURCE=*) source_dir=${setting#*=} ;;
            TARGET=*) target=${setting#*=} ;;
            TEMP_DIR=*) work_root=${setting#*=}; check_path "$work_root" ;;
            HEARTBEAT_SECONDS=*) heartbeat_seconds=${setting#*=} ;;
            *) die 2 "Unrecognized setting in $config. Use EXCEL, SOURCE, TARGET, TEMP_DIR and HEARTBEAT_SECONDS." ;;
        esac
    done < "$config" || die 1 "Cannot read $config"
fi
for path in "$excel" "$source_dir" "$target"; do check_path "$path"; done
case $excel in /*) ;; *) excel=$script_dir/$excel ;; esac
case $source_dir in /*) ;; *) source_dir=$script_dir/$source_dir ;; esac
case $target in /*) ;; *) target=$script_dir/$target ;; esac
case $work_root in
    '') work_root=${TMPDIR:-$script_dir}
        case $work_root in /*) ;; *) work_root=$here/$work_root ;; esac ;;
    /*) ;;
    *) work_root=$script_dir/$work_root ;;
esac
case $heartbeat_seconds in
    0) ;;
    ''|0*|*[!0-9]*|?????*) die 2 'HEARTBEAT_SECONDS must be an integer from 0 to 3600 without leading zeros.' ;;
    *) [ "$heartbeat_seconds" -le 3600 ] || die 2 'HEARTBEAT_SECONDS must be between 0 and 3600.' ;;
esac
seen=' '
while [ "$#" -gt 0 ]; do
    case $1 in
        --help|-h) usage; exit 0 ;;
        --legacy-file-date)
            [ "$mode" = report ] || die 2 '--legacy-file-date is only valid with report.'
            [ "$legacy_file_date" = no ] || die 2 'Repeated option: --legacy-file-date'
            legacy_file_date=yes
            shift
            continue ;;
        --excel|--source|--target|--temp-dir|--result|--sheet|--id-column|--file-column|--log) ;;
        *) die 2 "Unexpected option $1. See sh file-mapping.sh --help." ;;
    esac
    case $seen in *" $1 "*) die 2 "Repeated option: $1" ;; esac
    seen="$seen$1 "
    case ${2-} in ''|--*) die 2 "Missing value for $1" ;; esac
    check_path "$2"
    case $2 in /*) path=$2 ;; *) path=$here/$2 ;; esac
    case $1 in
        --excel) excel=$path ;;
        --source) source_dir=$path ;;
        --target) target=$path ;;
        --temp-dir) work_root=$path ;;
        --result) result=$path ;;
        --log) history_log=$path ;;
        --sheet) sheet=$2 ;;
        --file-column) file_column=$2 ;;
        --id-column) id_column=$2 ;;
    esac
    shift 2
done

if [ "$mode" = report ]; then
    [ -n "$history_log" ] || die 2 'Specify the original operation log: report --log FILE_log.csv'
    [ -f "$history_log" ] && [ -r "$history_log" ] && [ ! -L "$history_log" ] ||
        die 2 "Cannot read original operation log: $history_log"
elif [ -n "$history_log" ]; then
    die 2 '--log is only valid with report. No attachments were moved.'
fi

for tool in awk find sort mkdir rmdir dirname ln cat cmp date rm mv sh sleep; do
    has "$tool" || die 1 "Missing command: $tool"
done
check_path "$work_root"
tmp_root=$(physical_dir "$work_root") || die 1 "Cannot open temporary directory: $work_root. Choose an existing directory with TEMP_DIR or --temp-dir."
TMPDIR=$tmp_root
export TMPDIR

# Read the chosen worksheet as CSV with Info-ZIP unzip and POSIX awk.
# This fragment expects absolute $excel, optional $sheet, and private $tmp.
xlsx_to_csv() (
    command -v unzip >/dev/null 2>&1 || {
        printf '%s\n' 'Reading .xlsx requires unzip. A CSV export can be used instead.' >&2
        exit 1
    }

    xlsx_extract() {
        unzip -p "$excel" "$1" > "$2" || {
            printf 'Cannot extract XLSX archive member %s (unzip exit %s).\n' "$1" "$?" >&2
            return 1
        }
        if [ ! -s "$2" ]; then
            printf 'Empty XLSX archive member %s.\n' "$1" >&2
            return 1
        fi
    }

    xlsx_parse() {
        xlsx_error=$tmp/xlsx-error
        : > "$xlsx_error" || { printf '%s\n' 'Cannot create XLSX diagnostics file.' >&2; return 1; }
        if LC_ALL=C XLSX_SHEET_NAME=${sheet:-} XLSX_BASE=${xlsx_book:-} \
            XLSX_SHEET_ID=${xlsx_sid:-} XLSX_EPOCH=${xlsx_epoch:-0} XLSX_TMP=$tmp \
            XLSX_ERROR=$xlsx_error awk -v mode="$1" '
            BEGIN { RS = FS = "<"; apostrophe = sprintf("%c", 39); progress = ENVIRON["FM_PROGRESS"] }

            function fail(message) {
                error_file = ENVIRON["XLSX_ERROR"]
                print "Cannot read XLSX: " message > error_file
                close(error_file)
                failed = 1
                exit 1
            }

            function local_name(name) { sub(/^.*:/, "", name); return name }

            function utf8(code) {
                if (code < 1 || code > 1114111 || (code >= 55296 && code <= 57343) || code == 65534 || code == 65535)
                    fail("invalid Unicode character")
                if (code < 128) return sprintf("%c", code)
                if (code < 2048) return sprintf("%c%c", 192 + int(code / 64), 128 + code % 64)
                if (code < 65536) return sprintf("%c%c%c", 224 + int(code / 4096), 128 + int(code / 64) % 64, 128 + code % 64)
                return sprintf("%c%c%c%c", 240 + int(code / 262144), 128 + int(code / 4096) % 64, 128 + int(code / 64) % 64, 128 + code % 64)
            }

            function hex_number(digits, i, n, digit) {
                digits = tolower(digits)
                for (i = 1; i <= length(digits); i++) {
                    digit = index("0123456789abcdef", substr(digits, i, 1)) - 1
                    if (digit < 0) fail("invalid hexadecimal escape")
                    n = 16 * n + digit
                }
                return n
            }

            function entities(value, at, last, entity, result, code) {
                while ((at = index(value, "&")) != 0) {
                    result = result substr(value, 1, at - 1)
                    value = substr(value, at + 1)
                    last = index(value, ";")
                    if (!last) fail("unterminated XML entity")
                    entity = substr(value, 1, last - 1)
                    value = substr(value, last + 1)
                    if (entity == "amp") result = result "&"
                    else if (entity == "lt") result = result "<"
                    else if (entity == "gt") result = result ">"
                    else if (entity == "quot") result = result "\""
                    else if (entity == "apos") result = result apostrophe
                    else if (entity ~ /^#[0-9]+$/ || entity ~ /^#x[0-9A-Fa-f]+$/) {
                        code = substr(entity, 2, 1) == "x" ? hex_number(substr(entity, 3)) : substr(entity, 2) + 0
                        if (code < 32 && code != 9 && code != 10 && code != 13) fail("invalid XML character")
                        result = result utf8(code)
                    } else fail("unsupported XML entity")
                }
                return result value
            }

            function excel_escapes(value, code, low, result) {
                while (match(value, /_x[0-9A-Fa-f][0-9A-Fa-f][0-9A-Fa-f][0-9A-Fa-f]_/)) {
                    result = result substr(value, 1, RSTART - 1)
                    code = hex_number(substr(value, RSTART + 2, 4))
                    value = substr(value, RSTART + 7)
                    if (code >= 55296 && code <= 56319 && value ~ /^_x[0-9A-Fa-f][0-9A-Fa-f][0-9A-Fa-f][0-9A-Fa-f]_/) {
                        low = hex_number(substr(value, 3, 4))
                        if (low >= 56320 && low <= 57343) {
                            code = 65536 + (code - 55296) * 1024 + low - 56320
                            value = substr(value, 8)
                        }
                    }
                    result = result utf8(code)
                }
                return result value
            }

            function attributes(input, key, quote, stop, k) {
                for (k in attr) delete attr[k]
                while (input != "") {
                    sub(/^[[:space:]]+/, "", input)
                    if (input == "") break
                    if (!match(input, /^[A-Za-z_][A-Za-z0-9_.:-]*/)) fail("invalid XML attribute name")
                    key = substr(input, 1, RLENGTH)
                    input = substr(input, RLENGTH + 1)
                    if (!sub(/^[[:space:]]*=[[:space:]]*/, "", input) || (key in attr)) fail("invalid XML attribute")
                    quote = substr(input, 1, 1)
                    if (quote != "\"" && quote != apostrophe) fail("unquoted XML attribute")
                    input = substr(input, 2)
                    stop = index(input, quote)
                    if (!stop) fail("unterminated XML attribute")
                    attr[key] = entities(substr(input, 1, stop - 1))
                    input = substr(input, stop + 1)
                }
            }

            function member_path(target, base, part, components, normalized, count, top, i, result) {
                # AIX awk treats a bare slash as the end of a regexp even inside brackets.
                if (target == "" || substr(target, length(target), 1) == "/") fail("unsupported archive member path")
                if (substr(target, 1, 1) == "/") target = substr(target, 2)
                else { sub("[^/]*$", "", base); target = base target }
                count = split(target, components, "/")
                for (i = 1; i <= count; i++) {
                    part = components[i]
                    if (part == "" || part == ".") continue
                    if (part !~ /^[A-Za-z0-9._ -]+$/) fail("unsupported archive member path")
                    if (part == "..") {
                        if (top < 1) fail("archive member outside package")
                        top--
                    } else normalized[++top] = part
                }
                for (i = 1; i <= top; i++) result = result (i == 1 ? "" : "/") normalized[i]
                if (result == "" || result ~ /^-/) fail("invalid archive member path")
                return result
            }

            function relation(kind, target) {
                kind = attr["Type"]
                if (role == "package" && kind ~ /\/officeDocument$/) {
                    if (book != "" || attr["TargetMode"] == "External") fail("invalid workbook relationship")
                    book = member_path(attr["Target"], "")
                } else if (role == "parts" && attr["Id"] == ENVIRON["XLSX_SHEET_ID"]) {
                    if (worksheet != "" || kind !~ /\/worksheet$/ || attr["TargetMode"] == "External") fail("selected entry is not a worksheet")
                    worksheet = member_path(attr["Target"], ENVIRON["XLSX_BASE"])
                } else if (role == "parts" && kind ~ /\/(sharedStrings|styles)$/) {
                    if (attr["TargetMode"] == "External") fail("invalid worksheet support relationship")
                    target = member_path(attr["Target"], ENVIRON["XLSX_BASE"])
                    if (kind ~ /\/sharedStrings$/) {
                        if (strings_member != "") fail("duplicate shared strings relationship")
                        strings_member = target
                    } else {
                        if (styles_member != "") fail("duplicate styles relationship")
                        styles_member = target
                    }
                }
            }

            function date_style(format_id, code) {
                if (format_id >= 14 && format_id <= 17 || format_id == 22 || format_id >= 27 && format_id <= 31 || format_id >= 34 && format_id <= 36 || format_id >= 50 && format_id <= 58) return 1
                code = tolower(number_formats[format_id])
                gsub(/"[^"]*"|\\.|\[[^]]*\]/, "", code)
                return code ~ /[yd]/
            }

            function excel_date(value, days, millis, z, era, doe, yoe, year, doy, mp, day, month, time) {
                days = int(value + 0)
                if (value + 0 < 0 || value + 0 >= 2958466 || ENVIRON["XLSX_EPOCH"] != "1" && (days == 0 || days == 60)) return value
                millis = int((value - days) * 86400000 + 0.5)
                if (millis >= 86400000) millis = 86399999
                z = days - (ENVIRON["XLSX_EPOCH"] == "1" ? 24107 : (days > 60 ? 25569 : 25568)) + 719468
                era = int(z / 146097)
                doe = z - era * 146097
                yoe = int((doe - int(doe / 1460) + int(doe / 36524) - int(doe / 146096)) / 365)
                year = yoe + era * 400
                doy = doe - (365 * yoe + int(yoe / 4) - int(yoe / 100))
                mp = int((5 * doy + 2) / 153)
                day = doy - int((153 * mp + 2) / 5) + 1
                month = mp + (mp < 10 ? 3 : -9)
                year += (month <= 2)
                if (year > 9999) return value
                time = sprintf("%04d-%02d-%02d %02d:%02d:%02d", year, month, day, int(millis / 3600000), int(millis / 60000) % 60, int(millis / 1000) % 60)
                return millis % 1000 ? time sprintf(".%03d", millis % 1000) : time
            }

            function cell_position(reference, letters, row, i, pos, digit) {
                if (reference !~ /^[A-Z]+[1-9][0-9]*$/) fail("invalid worksheet cell address")
                letters = reference
                sub(/[0-9]+$/, "", letters)
                row = substr(reference, length(letters) + 1) + 0
                if (row != current_row) fail("cell address and row number disagree")
                for (i = 1; i <= length(letters); i++) {
                    digit = index("ABCDEFGHIJKLMNOPQRSTUVWXYZ", substr(letters, i, 1))
                    pos = pos * 26 + digit
                }
                return pos
            }

            function row_started(address, i) {
                if (address != "" && address !~ /^[1-9][0-9]*$/) fail("invalid worksheet row number")
                current_row = address == "" ? last_row + 1 : address + 0
                if (current_row > 1048576 || current_row <= last_row) fail("worksheet rows out of order or out of range")
                for (i in cells) delete cells[i]
                column = 0
            }

            function row_ended(i, field, delimiter) {
                if (last_row == 0 && current_row != 1) fail("worksheet must start with a header row")
                for (i = last_row + 1; i < current_row; i++) print "\"\""
                # Keep comparisons outside printf arguments for traditional AIX awk.
                delimiter = ""
                for (i = 1; i <= column; i++) {
                    field = cells[i]
                    gsub(/"/, "\"\"", field)
                    printf "%s\"%s\"", delimiter, field
                    delimiter = ","
                }
                if (!column) printf "\"\""
                printf "\n"
                last_row = current_row
                if (progress != "" && current_row % 10000 == 0) {
                    printf "Reading Excel worksheet | reached row %d\n", current_row > progress
                    close(progress)
                }
            }

            function start_element(name, parent, position, format_id, name_attr, k, id_attr) {
                parent = depth ? names[depth] : ""
                names[++depth] = name
                if (depth == 1) {
                    if (root_seen || name != expected_root) fail("invalid XML root in " role)
                    root_seen = 1
                }
                if ((role == "package" || role == "parts") && parent == "Relationships" && name == "Relationship") relation()
                else if (role == "workbook" && parent == "workbook" && name == "workbookPr") {
                    if (attr["date1904"] == "1" || attr["date1904"] == "true") epoch = 1
                } else if (role == "workbook" && parent == "sheets" && name == "sheet") {
                    name_attr = excel_escapes(attr["name"])
                    if ((ENVIRON["XLSX_SHEET_NAME"] == "" && selected == "") || ENVIRON["XLSX_SHEET_NAME"] == name_attr) {
                        id_attr = attr["r:id"]
                        if (id_attr == "") for (k in attr) if (k ~ /:id$/) id_attr = attr[k]
                        if (selected != "" || id_attr !~ /^[A-Za-z0-9._-]+$/) fail("invalid worksheet relationship ID")
                        selected = id_attr
                    }
                } else if (role == "styles") {
                    if (parent == "numFmts" && name == "numFmt") number_formats[attr["numFmtId"]] = attr["formatCode"]
                    if (parent == "cellXfs" && name == "xf") {
                        format_id = attr["numFmtId"] + 0
                        style_dates[style_count++] = date_style(format_id)
                    }
                } else if (role == "strings") {
                    if (parent == "sst" && name == "si") shared_text = ""
                    if (name == "t" && (parent == "si" || parent == "r" && names[depth - 2] == "si")) text_mode = "shared"
                } else if (role == "sheet") {
                    if (parent == "sheetData" && name == "row") row_started(attr["r"])
                    if (parent == "row" && name == "c") {
                        position = attr["r"] == "" ? column + 1 : cell_position(attr["r"])
                        if (position < 1 || position > 16384 || position <= column) fail("worksheet columns out of order or out of range")
                        column = position
                        cell_type = attr["t"]
                        cell_style = attr["s"] + 0
                        cell_text = ""
                    }
                    if (name == "v" && parent == "c" || name == "t" && (parent == "is" || parent == "r" && names[depth - 2] == "is")) text_mode = "cell"
                }
            }

            function end_element(name, parent, value) {
                if (!depth || names[depth] != name) fail("unbalanced XML in " role)
                parent = names[depth - 1]
                if (name == "t" || name == "v") text_mode = ""
                if (role == "strings" && parent == "sst" && name == "si") shared_strings[shared_count++] = excel_escapes(shared_text)
                if (role == "sheet" && parent == "row" && name == "c") {
                    value = cell_text
                    if (cell_type == "s" && value != "") {
                        if (value !~ /^[0-9]+$/ || !((value + 0) in shared_strings)) fail("missing shared string")
                        value = shared_strings[value + 0]
                    } else if ((cell_type == "" || cell_type == "n") && style_dates[cell_style] && value ~ /^-?[0-9]+([.][0-9]+)?([eE][+-]?[0-9]+)?$/) value = excel_date(value)
                    else if (cell_type == "b" && (value == "0" || value == "1")) value = value == "1" ? "TRUE" : "FALSE"
                    else value = excel_escapes(value)
                    cells[column] = value
                }
                if (role == "sheet" && parent == "sheetData" && name == "row") row_ended()
                delete names[depth--]
            }

            function content(value) {
                if (text_mode != "") {
                    gsub(/\r\n?/, "\n", value)
                    value = entities(value)
                    if (text_mode == "shared") shared_text = shared_text value
                    else cell_text = cell_text value
                }
            }

            function read_token(token, at, char, quote, head, tail, self_close, name) {
                if (comment || substr(token, 1, 3) == "!--") {
                    at = index(token, "-->")
                    comment = !at
                    if (at) content(substr(token, at + 3))
                    return
                }
                if (substr(token, 1, 1) == "?") {
                    at = index(token, "?>")
                    if (!at) fail("unterminated XML declaration")
                    if (substr(token, 1, 4) == "?xml" && tolower(token) ~ /encoding/ && tolower(token) !~ /utf-8|us-ascii/) fail("XML encoding is not UTF-8")
                    return
                }
                if (substr(token, 1, 1) == "!") fail("unsupported XML declaration")
                for (at = 1; at <= length(token); at++) {
                    char = substr(token, at, 1)
                    if (quote != "") { if (char == quote) quote = "" }
                    else if (char == "\"" || char == apostrophe) quote = char
                    else if (char == ">") break
                }
                if (at > length(token)) fail("unterminated XML element")
                head = substr(token, 1, at - 1)
                tail = substr(token, at + 1)
                if (substr(head, 1, 1) == "/") {
                    sub(/[[:space:]]+$/, "", head)
                    end_element(local_name(substr(head, 2)))
                } else {
                    self_close = sub(/\/[[:space:]]*$/, "", head)
                    if (!match(head, /^[A-Za-z_][A-Za-z0-9_.:-]*/)) fail("invalid XML element name")
                    name = local_name(substr(head, 1, RLENGTH))
                    attributes(substr(head, RLENGTH + 1))
                    start_element(name)
                    if (self_close) end_element(name)
                }
                content(tail)
            }

            function finish_document() {
                if (!root_seen || depth || comment) fail("truncated XML in " role)
                if (role == "sheet" && last_row < 1) fail("selected worksheet has no rows")
            }

            FNR == 1 {
                if (have_document) finish_document()
                have_document = 1
                root_seen = 0
                if (mode != "csv") role = mode
                else if (FILENAME == ENVIRON["XLSX_TMP"] "/xlsx-strings.xml") role = "strings"
                else if (FILENAME == ENVIRON["XLSX_TMP"] "/xlsx-styles.xml") role = "styles"
                else role = "sheet"
                expected_root = role == "package" || role == "parts" ? "Relationships" : (role == "strings" ? "sst" : (role == "styles" ? "styleSheet" : (role == "sheet" ? "worksheet" : "workbook")))
                prefix = $0
                if (substr(prefix, 1, 3) == sprintf("%c%c%c", 239, 187, 191)) prefix = substr(prefix, 4)
                if (prefix !~ /^[[:space:]]*$/) fail("XML encoding is not UTF-8, or invalid XML prefix")
                next
            }
            { read_token($0) }
            END {
                if (failed) exit 1
                if (!have_document) fail("empty XML file")
                finish_document()
                if (mode == "package") {
                    if (book == "") fail("workbook relationship not found")
                    print book
                } else if (mode == "workbook") {
                    if (selected == "") fail("worksheet not found")
                    print selected
                    print epoch + 0
                } else if (mode == "parts") {
                    if (worksheet == "") fail("worksheet relationship not found")
                    print worksheet
                    print strings_member
                    print styles_member
                }
            }
        ' "$2" ${3+"$3"} ${4+"$4"}; then
            return 0
        fi
        printf 'XLSX parser failed at stage %s.\n' "$1" >&2
        if [ -s "$xlsx_error" ]; then cat "$xlsx_error" >&2; fi
        return 1
    }

    # Feed awk regular XML files just like preview. Keep errors in the same
    # private directory as the samples, including on AIX shells with pipe quirks.
    if [ "$mode" = check ]; then
        declaration='<?xml version="1.0" encoding="UTF-8"?>'
        probe='<Relationships><Relationship Type="test/officeDocument" Target="./xl/workbook.xml"/></Relationships>'
        printf '%s\n' "$declaration" "$probe" > "$tmp/xlsx-package.xml" || die 1 'Cannot write workbook test XML.'
        xlsx_parse package "$tmp/xlsx-package.xml" > "$tmp/check-path" || die 1 'Workbook path test failed.'
        printf '%s\n' 'xl/workbook.xml' > "$tmp/check-expected" || die 1 'Cannot write expected workbook path.'
        cmp -s "$tmp/check-expected" "$tmp/check-path" || die 1 'Workbook path test returned an unexpected path.'
        # Exercise row_ended itself, including a missing middle cell and a quoted value.
        sample='<worksheet><sheetData><row r="1"><c r="A1" t="inlineStr"><is><t>a,&quot;b&quot;</t></is></c><c r="C1"><v>3</v></c></row><row r="2"><c r="B2"><v>2</v></c></row></sheetData></worksheet>'
        printf '%s\n' "$declaration" "$sample" > "$tmp/xlsx-sheet.xml" || die 1 'Cannot write worksheet test XML.'
        xlsx_parse csv "$tmp/xlsx-sheet.xml" > "$tmp/check-rows" || die 1 'Worksheet row test failed.'
        printf '%s\n' '"a,""b""","","3"' '"","2"' > "$tmp/check-expected" || die 1 'Cannot write expected worksheet rows.'
        cmp -s "$tmp/check-expected" "$tmp/check-rows" || die 1 'Worksheet row test returned unexpected cells.'
        exit 0
    fi

    xlsx_extract _rels/.rels "$tmp/xlsx-package.xml" || exit 1
    xlsx_book=$(xlsx_parse package "$tmp/xlsx-package.xml") || exit 1
    xlsx_extract "$xlsx_book" "$tmp/xlsx-workbook.xml" || exit 1
    xlsx_parse workbook "$tmp/xlsx-workbook.xml" > "$tmp/xlsx-selection" || exit 1
    { IFS= read -r xlsx_sid && IFS= read -r xlsx_epoch; } < "$tmp/xlsx-selection" || exit 1

    case $xlsx_book in
        */*) xlsx_rels=${xlsx_book%/*}/_rels/${xlsx_book##*/}.rels ;;
        *) xlsx_rels=_rels/$xlsx_book.rels ;;
    esac
    xlsx_extract "$xlsx_rels" "$tmp/xlsx-rels.xml" || exit 1
    xlsx_parse parts "$tmp/xlsx-rels.xml" > "$tmp/xlsx-parts" || exit 1
    {
        IFS= read -r xlsx_sheet_part && IFS= read -r xlsx_strings_part && IFS= read -r xlsx_styles_part
    } < "$tmp/xlsx-parts" || exit 1

    xlsx_extract "$xlsx_sheet_part" "$tmp/xlsx-sheet.xml" || exit 1
    set -- "$tmp/xlsx-sheet.xml"
    if [ -n "$xlsx_styles_part" ]; then
        xlsx_extract "$xlsx_styles_part" "$tmp/xlsx-styles.xml" || exit 1
        set -- "$tmp/xlsx-styles.xml" "$@"
    fi
    if [ -n "$xlsx_strings_part" ]; then
        xlsx_extract "$xlsx_strings_part" "$tmp/xlsx-strings.xml" || exit 1
        set -- "$tmp/xlsx-strings.xml" "$@"
    fi
    xlsx_parse csv "$@"
)

# Convert quoted UTF-8 CSV into XLSX. A preview also includes the source
# inventory collected during the scan. Process one worksheet at a time.
csv_to_xlsx() (
    if [ "$#" -ne 3 ]; then
        printf '%s\n' 'csv_to_xlsx needs an input CSV, an output path and a sheet name.' >&2
        exit 1
    fi
    if ! command -v zip >/dev/null 2>&1; then
        printf '%s\n' 'The zip command is required for XLSX output.' >&2
        exit 1
    fi
    extra_type=
    extra_sheet=
    extra_relationship=
    case $3 in
        'Mapping Table'|Result) ;;
        'Mapping Preview')
            extra_type='<Override PartName="/xl/worksheets/sheet2.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
            extra_sheet='<sheet name="Source Files" sheetId="2" r:id="rId3"/>'
            extra_relationship='<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet2.xml"/>'
            ;;
        *) printf '%s\n' "Unsupported worksheet name: $3" >&2; exit 1 ;;
    esac
    writer_input=$1
    writer_output=$2
    writer_sheet=$3
    writer_dir=$tmp/xlsx-writer
    unset ZIP ZIPOPT ZIP_OPTS
    LC_ALL=C
    export LC_ALL
    umask 077
    if [ -e "$writer_output" ] || [ -L "$writer_output" ]; then
        printf '%s\n' "XLSX output already exists: $writer_output" >&2
        exit 1
    fi
    mkdir "$writer_dir" || exit 1
    writer_cleanup() {
        writer_status=$?
        trap - 0 HUP INT TERM
        if ! rm -rf "$writer_dir"; then
            printf '%s\n' "Cannot clean XLSX work directory: $writer_dir" >&2
            writer_status=1
        fi
        exit "$writer_status"
    }
    trap writer_cleanup 0
    trap 'exit 1' HUP INT TERM
    # Keep the cleanup shell outside the directory. AIX cannot remove its cwd.
    (
    mkdir -p "$writer_dir/_rels" "$writer_dir/xl/_rels" "$writer_dir/xl/worksheets" || exit 1
    cd "$writer_dir" || exit 1

    cat > '[Content_Types].xml' <<XML || exit 1
<?xml version="1.0" encoding="UTF-8"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
  <Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>
  <Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
  $extra_type
</Types>
XML
    cat > _rels/.rels <<'XML' || exit 1
<?xml version="1.0" encoding="UTF-8"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>
XML
    cat > xl/workbook.xml <<XML || exit 1
<?xml version="1.0" encoding="UTF-8"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <bookViews><workbookView/></bookViews>
  <sheets><sheet name="$writer_sheet" sheetId="1" r:id="rId1"/>$extra_sheet</sheets>
</workbook>
XML
    cat > xl/_rels/workbook.xml.rels <<XML || exit 1
<?xml version="1.0" encoding="UTF-8"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
  $extra_relationship
</Relationships>
XML
    cat > xl/styles.xml <<'XML' || exit 1
<?xml version="1.0" encoding="UTF-8"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <fonts count="2">
    <font><sz val="11"/><name val="Calibri"/></font>
    <font><b/><sz val="11"/><color rgb="FFFFFFFF"/><name val="Calibri"/></font>
  </fonts>
  <fills count="7">
    <fill><patternFill patternType="none"/></fill>
    <fill><patternFill patternType="gray125"/></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FF1F4E78"/><bgColor indexed="64"/></patternFill></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FFD9F2E6"/><bgColor indexed="64"/></patternFill></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FFFFEBBD"/><bgColor indexed="64"/></patternFill></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FFFAD7D5"/><bgColor indexed="64"/></patternFill></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FFE7DBFA"/><bgColor indexed="64"/></patternFill></fill>
  </fills>
  <borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>
  <cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>
  <cellXfs count="7">
    <xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>
    <xf numFmtId="0" fontId="1" fillId="2" borderId="0" xfId="0" applyFont="1" applyFill="1"/>
    <xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0" applyAlignment="1"><alignment vertical="top" wrapText="1"/></xf>
    <xf numFmtId="0" fontId="0" fillId="3" borderId="0" xfId="0" applyFill="1"/>
    <xf numFmtId="0" fontId="0" fillId="4" borderId="0" xfId="0" applyFill="1"/>
    <xf numFmtId="0" fontId="0" fillId="5" borderId="0" xfId="0" applyFill="1"/>
    <xf numFmtId="0" fontId="0" fillId="6" borderId="0" xfId="0" applyFill="1"/>
  </cellXfs>
  <cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>
</styleSheet>
XML

    write_worksheet() {
    if ! awk -v sheet="$1" '
        function fail(message) {
            print "Cannot write XLSX (" sheet ", CSV line " NR "): " message > "csv-error"
            failed = 1
            exit 1
        }
        function column_name(n,    label) {
            while (n > 0) {
                label = substr("ABCDEFGHIJKLMNOPQRSTUVWXYZ", ((n - 1) % 26) + 1, 1) label
                n = int((n - 1) / 26)
            }
            return label
        }
        function escaped_text(value,    escaped, matched) {
            # Protect the leading underscore of literal OOXML escape notation.
            # XML 1.0 control characters use the OOXML escape notation.
            # Avoid NUL in the regular expression on AIX.
            while (match(value, /_[xX][0-9A-Fa-f][0-9A-Fa-f][0-9A-Fa-f]_|[\001-\010\013\014\016-\037]|\357\277[\276\277]/)) {
                matched = substr(value, RSTART, RLENGTH)
                escaped = escaped substr(value, 1, RSTART - 1)
                if (RLENGTH == 7) {
                    escaped = escaped "_x005F_" substr(matched, 2, 5)
                    # The final underscore can start another literal escape.
                    value = substr(value, RSTART + RLENGTH - 1)
                } else {
                    escaped = escaped escapes[matched]
                    value = substr(value, RSTART + RLENGTH)
                }
            }
            escaped = escaped value
            gsub(/&/, "\\&amp;", escaped)
            gsub(/</, "\\&lt;", escaped)
            gsub(/>/, "\\&gt;", escaped)
            gsub(/\r/, "\\&#13;", escaped)
            return escaped
        }
        function append_value(fragment) {
            value = value fragment
            if (length(value) > 98301)
                fail("cell exceeds the Excel text limit")
        }
        function write_cell(    code_units, style_attr) {
            if (++col > 16384)
                fail("row exceeds the Excel column limit")
            if (length(value) > 32767) {
                code_units = value
                gsub(/[\360-\364][\200-\277][\200-\277][\200-\277]/, "XX", code_units)
                gsub(/[\200-\277]/, "", code_units)
                if (length(code_units) > 32767)
                    fail("cell exceeds the Excel text limit")
            }
            if (!(col in names))
                names[col] = column_name(col)
            style_attr = ""
            if (row == 1) style_attr = " s=\"1\""
            else if (sheet == "Mapping Table" && (col == 7 || col == 8)) style_attr = " s=\"2\""
            else if (preview) {
                # Only generated row indices and counts are numbers. Never
                # interpret a filename, ID or user-supplied text as a formula.
                if (value == "") {
                    printf "<c r=\"%s%d\"/>\n", names[col], row
                    return
                }
                if (col in numeric) {
                    if (value !~ /^[0-9]+$/) fail("invalid preview count or row number")
                    printf "<c r=\"%s%d\"><v>%s</v></c>\n", names[col], row, value
                    value = ""
                    return
                }
                if (col == status_column && (value in colors))
                    style_attr = " s=\"" colors[value] "\""
            }
            printf "<c r=\"%s%d\" t=\"inlineStr\"%s><is><t xml:space=\"preserve\">%s</t></is></c>\n", names[col], row, style_attr, escaped_text(value)
            value = ""
        }
        BEGIN {
            FS = "\n"
            if (sheet == "Mapping Preview") {
                columns = split("15 19 52 46 19 20 24 23 43 28 52 68 32", widths, " ")
                status_column = 2
                numeric[1] = numeric[5] = 1
            } else if (sheet == "Source Files") {
                columns = split("19 46 68 20 25 52", widths, " ")
                status_column = 1
                numeric[4] = numeric[5] = 1
            }
            preview = (columns > 0)
            colors["Matched"] = 3
            colors["Not found"] = colors["Unmatched"] = 4
            colors["Invalid"] = 5
            colors["Conflict"] = colors["Mapping conflict"] = 6
            for (i = 1; i < 32; i++)
                escapes[sprintf("%c", i)] = sprintf("_x%04X_", i)
            escapes["\357\277\276"] = "_xFFFE_"
            escapes["\357\277\277"] = "_xFFFF_"
            print "<?xml version=\"1.0\" encoding=\"UTF-8\"?>"
            print "<worksheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\">"
            print "<sheetViews><sheetView workbookViewId=\"0\"><pane ySplit=\"1\" topLeftCell=\"A2\" activePane=\"bottomLeft\" state=\"frozen\"/><selection pane=\"bottomLeft\" activeCell=\"A2\" sqref=\"A2\"/></sheetView></sheetViews>"
            print "<sheetFormatPr defaultColWidth=\"22\" defaultRowHeight=\"15\"/>"
            if (preview) {
                print "<cols>"
                for (i = 1; i <= columns; i++)
                    printf "<col min=\"%d\" max=\"%d\" width=\"%d\" customWidth=\"1\"/>\n", i, i, widths[i]
                print "</cols>"
            } else if (sheet == "Mapping Table") {
                print "<cols><col min=\"1\" max=\"1\" width=\"19\" customWidth=\"1\"/>"
                print "<col min=\"2\" max=\"2\" width=\"24\" customWidth=\"1\"/>"
                print "<col min=\"3\" max=\"3\" width=\"31\" customWidth=\"1\"/>"
                print "<col min=\"4\" max=\"5\" width=\"45\" customWidth=\"1\"/>"
                print "<col min=\"6\" max=\"6\" width=\"30\" customWidth=\"1\"/>"
                print "<col min=\"7\" max=\"7\" width=\"72\" customWidth=\"1\"/>"
                print "<col min=\"8\" max=\"8\" width=\"90\" customWidth=\"1\"/></cols>"
            }
            print "<sheetData>"
        }
        {
            line = $0
            if (NR == 1)
                sub(/^\357\273\277/, "", line)
            if (!in_field) {
                if (++row > 1048576)
                    fail("sheet exceeds the Excel row limit")
                printf "<row r=\"%d\">\n", row
                col = 0
            }
            position = 1
            for (;;) {
                if (!in_field) {
                    if (substr(line, position, 1) != "\"")
                        fail("expected a quoted field")
                    position++
                    in_field = 1
                }
                quote = index(substr(line, position), "\"")
                if (!quote) {
                    append_value(substr(line, position) "\n")
                    next
                }
                append_value(substr(line, position, quote - 1))
                position += quote
                following = substr(line, position, 1)
                if (following == "\"") {
                    append_value("\"")
                    position++
                    continue
                }
                write_cell()
                in_field = 0
                if (following == "") {
                    if (sheet == "Mapping Table" && col != 8)
                        fail("the mapping table requires exactly eight fields per row")
                    if (preview && col != columns)
                        fail("expected " columns " fields per preview row")
                    if (col > widest)
                        widest = col
                    print "</row>"
                    next
                }
                if (following != ",")
                    fail("unexpected character after a quoted field")
                position++
            }
        }
        END {
            if (failed)
                exit 1
            if (in_field)
                fail("unterminated quoted field")
            if (!row)
                fail("the CSV has no header row")
            printf "</sheetData><autoFilter ref=\"A1:%s%d\"/></worksheet>\n", names[widest], row
        }
    ' "$2"; then
        if [ -f csv-error ]; then
            cat csv-error >&2
        fi
        exit 1
    fi
    }

    set -- xl/worksheets/sheet1.xml
    write_worksheet "$writer_sheet" "$writer_input" > "$1" || exit 1
    if [ -n "$extra_sheet" ]; then
        set -- "$1" xl/worksheets/sheet2.xml
        write_worksheet 'Source Files' "$tmp/source-files.csv" > "$2" || exit 1
    fi
    zip -q -X book.xlsx '[Content_Types].xml' _rels/.rels xl/workbook.xml \
        xl/_rels/workbook.xml.rels xl/styles.xml "$@" || exit 1
    ) || exit 1

    if [ -e "$writer_output" ] || [ -L "$writer_output" ]; then
        printf '%s\n' "XLSX output already exists: $writer_output" >&2
        exit 1
    fi
    if ! ln "$writer_dir/book.xlsx" "$writer_output" 2>/dev/null; then
        if [ -e "$writer_output" ] || [ -L "$writer_output" ] ||
            ! copy_new "$writer_dir/book.xlsx" "$writer_output"; then
            printf '%s\n' "Cannot publish XLSX output: $writer_output" >&2
            exit 1
        fi
    fi
    [ -f "$writer_output" ] && [ ! -L "$writer_output" ] || exit 1
)

# Parse UTF-8 CSV once. The work files used for sorting contain only validated
# path components and row numbers. Original free text stays in the CSV files.
read_records() {
    FM_DIR=$tmp FM_NAME=$file_column FM_ID=$id_column FM_MODE=$mode FM_LOG_DEPTH=$1 FM_LEGACY_DATE=$legacy_file_date awk '
    function fail(msg) {
        print "Input error near line " NR ": " msg > err
        bad=1
        exit 2
    }
    function trim(v) { sub(/^[ \t\r\n]+/,"",v); sub(/[ \t\r\n]+$/,"",v); return v }
    function quote(v) { gsub(/"/,"\"\"",v); return "\"" v "\"" }
    function pick(i) { return i>0 && i<=n ? trim(cell[i]) : "" }
    function parse(s,    end,v,nextline) {
        n=0
        for (;;) {
            if (substr(s,1,1)=="\"") {
                s=substr(s,2)
                v=""
                for (;;) {
                    end=index(s,"\"")
                    if (!end) {
                        if ((getline nextline)<=0) fail("unclosed quoted field")
                        sub(/\r$/,"",nextline)
                        v=v s "\n"
                        s=nextline
                        continue
                    }
                    v=v substr(s,1,end-1)
                    s=substr(s,end+1)
                    if (substr(s,1,1)!="\"") break
                    v=v "\""
                    s=substr(s,2)
                }
                if (s!="" && substr(s,1,1)!=",") fail("unexpected character after closing quote")
            } else {
                end=index(s,",")
                v=end ? substr(s,1,end-1) : s
                if (index(v,"\"")) fail("quote in an unquoted field")
                s=end ? substr(s,end) : ""
            }
            cell[++n]=v
            if (s=="") break
            s=substr(s,2)
        }
    }
    function lookup(s) {
        s=toupper(trim(s))
        if (s in pos) {
            if (pos[s]<0) fail("duplicate header " s)
            return pos[s]
        }
        return 0
    }
    function choose(s,aliases,option,    i,k,v) {
        if (s!="") {
            v=lookup(s)
            if (v) return v
            s=toupper(s)
            if (s ~ /^[A-Z]+$/ && length(s)<=3) {
                for (i=1;i<=length(s);i++) v=26*v+index("ABCDEFGHIJKLMNOPQRSTUVWXYZ",substr(s,i,1))
                if (v>0 && v<=width) return v
            }
            fail("invalid " option " selection: " s)
        }
        for (i=1;i<=width;i++) {
            k=toupper(trim(cell[i]))
            gsub(/[ _\t-]/,"",k)
            if (k ~ aliases) {
                if (v) fail("ambiguous column, use " option)
                v=i
            }
        }
        if (!v) fail("column not found, use " option)
        return v
    }
    function headers(    i,k) {
        width=n
        for (i=1;i<=width;i++) {
            k=toupper(trim(cell[i]))
            if (k!="") pos[k]=(k in pos ? -1 : i)
        }
        file_dt=lookup("FILE_CREATE_DATETIME")
        business_dt=lookup("BUSINESS_CREATE_DATETIME")
        typ=lookup("GC_CTX_TYPE_CD")
        # Never silently choose an attachment year for a new archive. Only
        # historical report reconstruction may use the original date rule.
        legacy=(recover && (ENVIRON["FM_LEGACY_DATE"]=="yes" || (!business_dt && file_dt && typ)))
        if (legacy && (!file_dt || !typ)) fail("legacy reports require FILE_CREATE_DATETIME and GC_CTX_TYPE_CD")
        dt=legacy ? file_dt : business_dt
        if (typ && !dt) fail("missing BUSINESS_CREATE_DATETIME column. Add the column. Empty cells use NULL_DATE.")
        if (dt && !typ) fail("missing GC_CTX_TYPE_CD column")
        id=dt ? lookup("CTX_ID") : 0
        if (!id) id=choose(ENVIRON["FM_ID"],"^(WONO|WORKORDERNUMBER|WORKORDER|ID|CTXID|编号|工单号)$","--id-column")
        stored=lookup("STORED_FILE_NAME")
        fn=stored
        if (!fn || ENVIRON["FM_NAME"]!="") fn=choose(ENVIRON["FM_NAME"],"^(FILENAME|ATTACHMENT|ATTACHMENTNAME|ATTACHMENTFILENAME|DOCNAME|DOCUMENTNAME|文件名|文件名称|附件名称|附件文件名)$","--file-column")
        if (id==fn || id==dt || id==typ || fn==dt || fn==typ || id==file_dt || fn==file_dt) fail("select distinct columns")
        if (!stored) stored=fn
        num=lookup("BUSINESS_NUMBER")
        orig=lookup("ORIGINAL_FILE_NAME")
        uploaded=lookup("UPLOADED_FILE_NAME")
        display=lookup("DISPLAY_FILE_NAME")
        generic=lookup("FILE_NAME")
    }
    function yearOf(s,   a,b,y,m,d,last,t) {
        if (s ~ /^[0-9][0-9][0-9][0-9]-[0-9][0-9]-[0-9][0-9]-[0-9][0-9]\.[0-9][0-9]\.[0-9][0-9](\.[0-9]+)?$/) {
            s=substr(s,1,10) " " substr(s,12,2) ":" substr(s,15,2) ":" substr(s,18)
        }
        if (index(s,"/")) {
            if (index(s,"-")) return ""
            gsub("/", "-", s)
        }
        if (s !~ /^[0-9][0-9][0-9][0-9]-[0-9][0-9]?-[0-9][0-9]?([ T][0-9][0-9]:[0-9][0-9](:[0-9][0-9](\.[0-9]+)?)?)?$/) return ""
        split(s,a,/[ T]/)
        if (a[2]!="") {
            split(a[2],t,/[:.]/)
            if (t[1]+0>23 || t[2]+0>59 || t[3]+0>59 || length(t[4])>9) return ""
        }
        split(a[1],b,"-")
        y=b[1]+0; m=b[2]+0; d=b[3]+0
        if (y<1 || m<1 || m>12 || d<1) return ""
        last=days[m]
        if (m==2 && y%4==0 && (y%100!=0 || y%400==0)) last++
        return d<=last ? b[1] : ""
    }
    function component(v) {
        return v!="" && v!="." && v!=".." && v !~ /[. ]$/ && !index(v,"/") && !index(v,"\\") &&
               v !~ /[[:cntrl:]<>:"|?*]/ &&
               toupper(v) !~ /^(CON|PRN|AUX|NUL|COM[1-9]|LPT[1-9])(\..*)?$/
    }
    # Historical logs have no row ID. Use the exact source filename and the
    # relative year/type/ID (or just ID) from the actual destination, so the
    # log and table can be read together on a different machine.
    function event(    dir,pieces,parts,i,msg) {
        if (n!=7) fail("expected a seven-column operation log")
        if (row==1) {
            if (cell[1]!="Time" || cell[2]!="Identifier" || cell[3]!="File Name" ||
                cell[4]!="Source" || cell[5]!="Destination" || cell[6]!="Status" ||
                cell[7]!="Reason") fail("wrong log headers")
            return
        }
        if (!component(cell[3]) || (cell[6]!="Mapped" && cell[6]!="Move failed"))
            fail("invalid log filename or status")
        msg=cell[7]
        gsub(/[\t\r\n]/," ",msg)
        if (cell[6]=="Move failed" && msg=="") msg="No failure detail in the operation log."
        if (cell[5]=="" && cell[2]=="" && cell[6]=="Move failed") {
            # A source deletion failure is logged without a destination.
            print cell[3] "\t\tMove failed\t" msg
            return
        }
        pieces=split(cell[5],parts,"/")
        if (pieces<=depth || parts[pieces]=="" || ("d" parts[pieces-1])!=("d" cell[2]))
            fail("invalid log destination or identifier")
        dir=""
        for (i=pieces-depth; i<pieces; i++) {
            if (!component(parts[i])) fail("invalid destination folder in log")
            if (dir!="") dir=dir "/"
            dir=dir parts[i]
        }
        if (cell[5] ~ /[\t\r\n]/) fail("invalid control character in destination")
        print cell[3] "\t" dir "\t" cell[6] "\t" msg "\t" cell[5] "\t" row
    }
    function original_name(    original) {
        original=pick(orig)
        if (original=="") original=pick(uploaded)
        if (original=="") original=pick(display)
        if (original=="") original=pick(generic)
        return original
    }
    # Only retain review fields, not unrelated database columns. Escape the
    # record separator and tab so one logical Excel row stays on one TSV line.
    function packed(value) {
        gsub(/%/,"%25",value)
        gsub(/\t/,"%09",value)
        gsub(/\n/,"%0A",value)
        gsub(/\r/,"%0D",value)
        return value
    }
    function preview_row(    fields,preview_number) {
        # Only the preview substitutes the folder ID when the header is missing.
        preview_number=num ? pick(num) : ident
        fields=quote(kind) "," quote(preview_number) "," quote(ident) "," quote(original_name()) "," quote(stamp)
        print row "\t" packed(quote(name)) "\t" packed(fields) "\t" packed(quote(business_stamp)) > review
    }
    function source_number(type_code, value) {
        type_code=toupper(type_code)
        gsub(/[ _]+/, "_", type_code)
        if (type_code=="COC" || type_code=="TERM_WO_ORDER" || type_code=="TERM_WORK_ORDER") return value
        return ""
    }
    function write_row(    i,v,original,number,server,record,projection) {
        record=""
        for (i=1;i<=width;i++) {
            v=i<=n ? cell[i] : ""
            record=record (i>1 ? "," : "") quote(v)
        }
        if (row==1) {
            print bom record ",\"Mapping Status\",\"Failure Reason\"" > raw
            if (recover) {
                if (dt) print "3" > layout
                else print "1" > layout
            }
            return
        }
        # Use a single physical line per record in the temporary result file.
        gsub(/%/,"%25",record)
        gsub(/\n/,"%0A",record)
        original=original_name()
        number=pick(num); server=pick(stored)
        if (kind!="" || number!="" || original!="" || server!="" || stamp!="" || business_stamp!="" || ident!="" || name!="") {
            # Column B is the folder ID. Column C may only use the source value.
            projection=quote(kind) "," quote(ident) "," quote(source_number(kind,number)) "," quote(original) "," quote(server) "," quote(stamp)
            gsub(/%/,"%25",projection)
            gsub(/\n/,"%0A",projection)
            gsub(/\t/,"%09",projection)
        }
        # Join by input row number after delivery. Do not collapse repeated rows.
        print row "\t" projection "\t" record > raw
    }
    BEGIN {
        FS="\n"
        progress=ENVIRON["FM_PROGRESS"]
        root=ENVIRON["FM_DIR"]
        err=root "/error"; raw=root "/raw"; layout=root "/layout"
        invalid=root "/early"; valid=root "/valid"
        recover=(ENVIRON["FM_MODE"]=="report")
        preview=(ENVIRON["FM_MODE"]=="preview")
        review=root "/review"
        apply=(ENVIRON["FM_MODE"]=="apply" || recover)
        depth=ENVIRON["FM_LOG_DEPTH"]+0
        bom=sprintf("%c%c%c",239,187,191)
        split("31 28 31 30 31 30 31 31 30 31 30 31",days," ")
    }
    {
        line=$0
        if (NR==1 && substr(line,1,3)==bom) line=substr(line,4)
        sub(/\r$/,"",line)
        parse(line)
        row++
        if (progress!="" && row>1 && (row-1)%10000==0) {
            if (depth) printf "Reading operation log | %d entries read\n", row-1 > progress
            else printf "Validating input rows | %d records read\n", row-1 > progress
            close(progress)
        }
        if (depth) { event(); next }
        if (row==1) {
            headers()
            if (apply) write_row()
            next
        }
        while (n>width && cell[n]=="") n--
        if (n>width) fail("more data fields than headers")
        ident=pick(id); name=pick(fn); stamp=pick(file_dt); kind=pick(typ)
        business_stamp=pick(business_dt)
        if (apply) write_row()
        if (ident=="" && name=="" && stamp=="" && business_stamp=="" && kind=="" && pick(num)=="" &&
            pick(orig)=="" && pick(uploaded)=="" && pick(display)=="" && pick(generic)=="" && pick(stored)=="") next
        if (preview) preview_row()
        year=""
        if (legacy) year=yearOf(stamp)
        else if (dt) {
            if (business_stamp=="" || toupper(business_stamp)=="NULL") year="NULL_DATE"
            else year=yearOf(business_stamp)
        }
        problem=""
        if (!component(ident)) problem="Invalid or blank identifier."
        else if (!component(name)) problem="Invalid or blank file name."
        else if (dt && year=="") problem=(legacy ? "Invalid FILE_CREATE_DATETIME." : "Invalid BUSINESS_CREATE_DATETIME.")
        else if (typ && !component(kind)) problem="Invalid GC_CTX_TYPE_CD."
        if (problem!="") {
            if (preview) {
                if (!component(ident)) problem=(ident=="" ? "Missing folder ID." : "Invalid folder ID.")
                else if (!component(name)) problem=(name=="" ? "Missing file name." : "Invalid file name. Use a file name without its path.")
                else if (typ && kind=="" && year!="") problem="Missing GC_CTX_TYPE_CD."
            }
            print row "\tMove failed\t" problem > invalid
            next
        }
        group=dt ? year "/" kind : "-"
        folder=dt ? group "/" ident : ident
        print tolower(group) "\t" group "\t" tolower(folder) "\t" folder "\t" name "\t" row > valid
    }
    END {
        if (!bad && row<1) fail("empty input")
    }' "${2:-$tmp/input.csv}"
}

# find passes batches as arguments. Reject control characters before making TSV,
# so even a file with a line break can never produce a second, invented path.
scan_files() {
    find "$source_dir" -type f -exec sh -c '
        excluded=$1; input=$2; script=$3; config=$4; tab=$5; cr=$6; nl=$7; legacy=$8
        shift 8
        for file do
            case $file in
                "$excluded"/*|"$input"|"$script"|"$config"|"$legacy") continue ;;
                *"$tab"*|*"$cr"*|*"$nl"*) echo "A source path contains a tab or line break." >&2; exit 1 ;;
            esac
            printf "%s\t%s\n" "${file##*/}" "$file" || exit 1
        done
    ' sh "$tmp" "$excel" "$script_path" "$config" "$tab" "$cr" "$nl" "$legacy_config" {} + > "$tmp/files" || return 1
    set_phase 'Sorting scanned filenames'
    sort -T "$tmp" -t "$tab" -k1,1 -k2,2 "$tmp/files" > "$tmp/sources"
}

# Replay only what the operator supplied. Merge sorted records in bounded
# memory. A failed delivery to one folder must not spoil a different folder.
recover_records() {
    IFS= read -r log_depth < "$tmp/layout" || return 1
    case $log_depth in 1|3) ;; *) return 1 ;; esac
    if ! read_records "$log_depth" "$history_log" > "$tmp/events"; then
        if [ -s "$tmp/error" ]; then cat "$tmp/error" >&2; fi
        return 1
    fi
    set_phase 'Matching the operation log to input rows'
    sort -T "$tmp" -t "$tab" -k1,1 -k2,2 -k6,6n "$tmp/events" > "$tmp/replay" || return 1
    FM_DIR=$tmp awk -F '\t' '
        function advance(    line,rc) {
            rc=(getline line < events)
            if (rc<0) { broken=1; exit 1 }
            if (!rc) { key=""; return }
            split(line,data,"\t")
            key="f" data[1] "\t" data[2]
        }
        BEGIN {
            events=ENVIRON["FM_DIR"] "/replay"
            advance()
        }
        {
            filename="f" $1
            pair=filename "\t" $2
            if (pair!=previous) {
                if (filename!=previous_file) {
                    cleanup_failure=""
                    while (key==filename "\t") {
                        cleanup_failure=data[4]
                        advance()
                    }
                    previous_file=filename
                }
                if (key!="" && key<pair) { broken=1; exit 1 }
                state="Not found"; paths=""
                reason="Not found in the selected log. No transfer recorded for this file and folder."
                while (key==pair) {
                    if (data[3]=="Move failed") {
                        state="Move failed"; reason=data[4]
                    } else {
                        # Retain confirmed destinations even if another copy
                        # failed or the original source could not be removed.
                        paths=paths "\t" data[5]
                        if (state!="Move failed") {state="Mapped"; reason=""}
                    }
                    advance()
                }
                if (cleanup_failure!="" && state=="Mapped") {
                    state="Move failed"; reason=cleanup_failure
                }
                previous=pair
            }
            print $3 "\t" state "\t" reason paths
        }
        END { if (broken || key!="") exit 1 }
    ' "$tmp/rules" >> "$tmp/early" || return 1
}

# Sort on disk so memory is bounded by one filename group, not by all files.
prepare_rules() {
    sort -T "$tmp" "$tmp/valid" > "$tmp/by-folder" || return 1
    awk -F '\t' '
        ("x"$1==prevGroup && "x"$2!=group) { print "g" $1 }
        ("x"$3==prevFolder && "x"$4!=folder) { print "d" $3 }
        {prevGroup="x"$1; group="x"$2; prevFolder="x"$3; folder="x"$4}
    ' "$tmp/by-folder" > "$tmp/ambiguous" || return 1
    FM_DIR=$tmp awk -F '\t' '
        BEGIN { early=ENVIRON["FM_DIR"] "/early" }
        FILENAME==ARGV[1] { conflict[$0]=1; next }
        {
            group_key="g" $1
            folder_key="d" $3
            if ((group_key in conflict) || (folder_key in conflict)) {
                print $6 "\tMapping conflict\tFolders differ only by case." >> early
                next
            }
            print $5 "\t" $4 "\t" $6
        }
    ' "$tmp/ambiguous" "$tmp/by-folder" > "$tmp/by-name" || return 1
    sort -T "$tmp" -t "$tab" -k1,1 -k2,2 "$tmp/by-name" > "$tmp/rules"
}

match_files() {
    FM_DIR=$tmp FM_MODE=$mode awk -F '\t' '
    function quoted(s) { gsub(/"/,"\"\"",s); return "\"" s "\"" }
    # The source stream is consumed exactly once. Record every physical path,
    # including those skipped before, between and after matching names.
    function emit_source(rows,dirs,    status,note) {
        status="Unmatched"
        note="No eligible mapping row with this exact file name."
        if (rows) {
            status="Matched"
            note=""
            if (dirs>1) note="Multiple destination folders."
            else if (rows>1) note="Repeated rows for one destination."
        }
        print quoted(status) "," quoted(substr(current,2)) "," quoted(path) "," quoted(rows+0) "," quoted(dirs+0) "," quoted(note) > file_report
    }
    function advance(rows,dirs,    entry,rc,j) {
        if (preview && current!="") emit_source(rows,dirs)
        rc=(getline entry < sources)
        if (rc<0) {broken=1; exit 1}
        if (!rc) {current=""; return}
        j=index(entry,"\t")
        current="f" substr(entry,1,j-1)
        path=substr(entry,j+1)
        scanned++
    }
    function finish(   i,first,before) {
        if (!count) return
        before=hits+0
        first=path
        while (current==name) {
            hits++
            if (apply) {
                for (i=1;i<=count;i++)
                    print path "\t" folders[i] "\t" jobs[i] "\t" group "\t" i "\t" count > actions
            }
            advance(group_rows,count)
        }
        if (preview) print group "\t" (hits-before) "\t" first "\t" group_rows "\t" count > metrics
        group_rows=0
        count=0
    }
    BEGIN {
        root=ENVIRON["FM_DIR"]
        sources=root "/sources"; bindings=root "/bindings"; early=root "/early"
        actions=root "/actions"; uniqueFolders=root "/folders"
        apply=(ENVIRON["FM_MODE"]=="apply")
        preview=(ENVIRON["FM_MODE"]=="preview")
        if (preview) {
            metrics=root "/metrics"
            file_report=root "/source-files.csv"
            bom=sprintf("%c%c%c",239,187,191)
            print bom "\"Status\",\"File Name\",\"Source Path\",\"Matching Rows\",\"Destination Folders\",\"Remark\"" > file_report
        }
        progress=ENVIRON["FM_PROGRESS"]
        advance()
    }
    {
        if (progress!="" && NR>1 && (NR-1)%10000==0) {
            printf "Matching filenames | %d rows checked, %d matched\n", NR-1, matched+0 > progress
            close(progress)
        }
        if ("f"$1!=name) {
            finish()
            name="f"$1
            group++
            while (current!="" && current<name) advance()
        }
        if (current!=name) {
            missing++
            print $3 "\tNot found\t" >> early
            next
        }
        if (!count || "d"folders[count]!="d"$2) {
            count++
            folders[count]=$2
            jobs[count]=++job
            print $2 > uniqueFolders
        }
        matched++
        group_rows++
        if (apply) print $3 "\t" jobs[count] "\t" group > bindings
        if (preview) print $3 "\t" group "\t" $2 > bindings
    }
    END {
        if (broken) exit 1
        finish()
        while (current!="") advance()
        printf "Scanned %d files. Matched %d files across %d rows. Not found: %d rows.\n",scanned,hits,matched,missing
    }' "$tmp/rules" || return 1
    sort -T "$tmp" -u "$tmp/folders" > "$tmp/distinct" || return 1
    awk -F '\t' '
        FILENAME==ARGV[1] { total++; next }
        $2=="Move failed" { invalid++ }
        $2=="Mapping conflict" { conflicts++ }
        END { printf "Destination folders: %d. Invalid: %d rows. Conflicts: %d rows.\n",total,invalid,conflicts }
    ' "$tmp/distinct" "$tmp/early"
}

# Use hard links for a single destination on the same filesystem. When copying,
# reserve a new name with noclobber and verify the bytes before removing sources.
copy_new() (
    set -C
    exec 3>"$2" || exit 1
    if ! cat "$1" >&3 || ! cmp -s "$1" "$2"; then
        rm -f "$2"
        exit 1
    fi
)

make_folder() {
    branch=$target
    case $branch/$1/ in "$source_dir/"*) return 1 ;; esac
    [ -d "$branch" ] && [ ! -L "$branch" ] || return 1
    remaining=$1
    while [ -n "$remaining" ]; do
        part=${remaining%%/*}
        case $part in ''|.|..) return 1 ;; esac
        branch=$branch/$part
        [ ! -L "$branch" ] || return 1
        if [ ! -d "$branch" ]; then mkdir "$branch" || return 1; fi
        case $remaining in
            */*) remaining=${remaining#*/} ;;
            *) break ;;
        esac
    done
}

save_file() {
    destination=$target/$folder/$filename
    [ -f "$src" ] && [ ! -L "$src" ] || { reason='Source unavailable'; return 1; }
    make_folder "$folder" || { reason='Cannot create or access destination directory'; return 1; }
    base=$filename
    ext=
    case $filename in
        ?*.*) base=${filename%.*}; ext=.${filename##*.} ;;
    esac
    number=1
    while exists "$destination" || [ "$destination" = "$result" ] || [ "$destination" = "$mapping" ]; do
        number=$((number+1))
        destination=$target/$folder/${base}_$number$ext
    done
    if [ "$total" -eq 1 ] && ln "$src" "$destination" 2>/dev/null; then
        [ -f "$destination" ] && [ ! -L "$destination" ] && return 0
        reason='Cannot confirm new destination'
        return 1
    fi
    if exists "$destination" || ! copy_new "$src" "$destination"; then
        reason='Cannot create or verify destination'
        return 1
    fi
}

# Directory names may contain double quotes and need CSV escaping.
log_operation() {
    printf '"%s","%s","%s","%s","%s","%s","%s"\n' "$when" "$1" "$filename" "$csv_src" "$2" "$3" "$4" >&4 ||
        die 1 'Cannot write operation log. Check the output filesystem.'
}

archive_files() {
    processed=0
    save_seq=0
    # Actions only exist for matched source files. Never create folders from
    # workbook rows alone, including those in the NULL_DATE bucket.
    while IFS="$tab" read -r src folder job group ordinal total; do
        filename=${src##*/}
        if [ "$ordinal" -eq 1 ]; then
            complete=yes
            when=$(date '+%Y-%m-%d %H:%M:%S') || die 1 'Cannot read the system clock.'
            csv_src=$src
            case $src in
                *'"'*) csv_src=$(printf '%s\n' "$src" | awk '{gsub(/"/,"\"\"");print}') || die 1 'Cannot quote path.' ;;
            esac
        fi
        if save_file; then
            status=Mapped
            reason=
        else
            status='Move failed'
            complete=no
            printf 'j%s\t%s\n' "$job" "$reason" >> "$tmp/failures" || die 1 'Cannot record a failure.'
        fi
        csv_dest=$destination
        case $destination in
            *'"'*) csv_dest=$(printf '%s\n' "$destination" | awk '{gsub(/"/,"\"\"");print}') || die 1 'Cannot quote path.' ;;
        esac
        log_operation "${folder##*/}" "$csv_dest" "$status" "$reason"
        if [ "$status" = Mapped ]; then
            # Use the final reserved name after collision handling. Log first
            # so the report can be rebuilt even if the temporary disk fills.
            save_seq=$((save_seq+1))
            printf '%s\t%s\t%s\n' "$job" "$save_seq" "$destination" >> "$tmp/saved" ||
                die 1 "Cannot record the saved path. Check $log before retrying."
        fi
        if [ "$ordinal" -eq "$total" ] && [ "$complete" = yes ]; then
            if [ ! -f "$src" ] || [ -L "$src" ] || ! rm "$src"; then
                reason='Destination saved but source could not be deleted'
                printf 'g%s\t%s\n' "$group" "$reason" >> "$tmp/failures" || die 1 'Cannot record a failure.'
                log_operation '' '' 'Move failed' "$reason"
            fi
        fi
        if [ "$ordinal" -eq "$total" ] && [ -n "${FM_PROGRESS:-}" ]; then
            processed=$((processed+1))
            if [ $((processed % 100)) -eq 0 ]; then
                printf 'Archiving attachments | %s source files processed\n' "$processed" > "$FM_PROGRESS" || return 1
            fi
        fi
    done < "$tmp/actions"
}

build_result() {
    # All rows for one job share its actual destinations. External sort keeps
    # RAM bounded when the same source was distributed to multiple folders.
    sort -T "$tmp" -t "$tab" -k1,1n -k2,2n "$tmp/saved" > "$tmp/saved-by-job" || return 1
    FM_DIR=$tmp awk -F '\t' '
        function advance(    line,rc) {
            rc=(getline line < saved)
            if (rc<0) {broken=1; exit 1}
            if (!rc) {pending=0; return}
            if (split(line,p,"\t")!=3 || p[1]+0<1 || p[3]=="") {broken=1; exit 1}
            pending=p[1]+0
        }
        BEGIN {saved=ENVIRON["FM_DIR"] "/saved-by-job"; advance()}
        FILENAME==ARGV[1] { reason[$1]=$2; next }
        {
            j="j"$2; g="g"$3
            if ($2+0!=job) {
                job=$2+0; paths=""
                while (pending==job) {
                    paths=paths "\t" p[3]
                    advance()
                }
            }
            if (j in reason) print $1 "\tMove failed\t" reason[j] paths
            else if (g in reason) print $1 "\tMove failed\t" reason[g] paths
            else if (paths!="") print $1 "\tMapped\t" paths
            else {broken=1; exit 1}
        }
        END {if (broken || pending) exit 1}
    ' "$tmp/failures" "$tmp/bindings" > "$tmp/delivered" || return 1
    sort -T "$tmp" -n -k1,1 "$tmp/early" "$tmp/delivered" > "$tmp/status" || return 1
    FM_DIR=$tmp awk -F '\t' '
        function advance(   rc,s) {
            rc=(getline s < status_file)
            if (rc<0) exit 1
            if (rc==0) {wanted=0; return}
            parts=split(s,info,"\t"); wanted=info[1]+0
        }
        function quoted(value) {
            gsub(/"/,"\"\"",value)
            return "\"" value "\""
        }
        BEGIN {
            status_file=ENVIRON["FM_DIR"] "/status"
            user_file=ENVIRON["FM_DIR"] "/mapping.csv"
            bom=sprintf("%c%c%c",239,187,191)
            print bom "\"Business Type\",\"Business Number\",\"Source Business Number\",\"Original File Name\",\"Server File Name\",\"File Creation Time\",\"remark\",\"Final File Path\"" > user_file
            advance()
        }
        NR==1 { print; next }
        {
            pos=index($0,"\t")
            id=substr($0,1,pos-1)+0
            record=substr($0,pos+1)
            cut=index(record,"\t")
            if (!cut) exit 1
            projection=substr(record,1,cut-1)
            record=substr(record,cut+1)
            gsub(/%09/,"\t",projection)
            gsub(/%0A/,"\n",projection)
            gsub(/%25/,"%",projection)
            gsub(/%0A/,"\n",record)
            gsub(/%25/,"%",record)
            state=""; reason=""; final_paths=""
            if (wanted==id) {
                state=info[2]; reason=info[3]
                for (i=4; i<=parts; i++) {
                    if (i>4) final_paths=final_paths "\n"
                    final_paths=final_paths info[i]
                }
                if (state=="Mapped" && final_paths=="") exit 1
                if (state=="Mapping conflict" || state=="Move failed") errors++
                advance()
            }
            if (projection!="") {
                if (state=="Mapped") {
                    remark="mapped"
                    mapped_rows++
                }
                else if (state=="Not found") {
                    missing_rows++
                    remark=reason
                    if (remark=="") remark="Not found: no exact filename match in the source folder (case-sensitive)."
                } else if (state=="Mapping conflict" || state=="Move failed") remark=state ": " reason
                else exit 1
                print projection "," quoted(remark) "," quoted(final_paths) > user_file
            }
            print record "," quoted(state) "," quoted(reason)
        }
        END {
            if (wanted) exit 1
            stats=ENVIRON["FM_DIR"] "/nfailed"
            print errors+0 > stats
            counts=ENVIRON["FM_DIR"] "/counts"
            print mapped_rows+0, missing_rows+0 > counts
        }
    ' "$tmp/raw" > "$tmp/result.csv"
}

# Build beside the report destination so publication never overwrites an old file.
publish_report() {
    if [ "$output_format" = xlsx ]; then
        csv_to_xlsx "$1" "$stage/output.xlsx" "$2" || return 1
        ready=$stage/output.xlsx
    else
        ready=$1
    fi
    if exists "$3"; then return 1; fi
    if ! ln "$ready" "$3" 2>/dev/null; then
        exists "$3" && return 1
        copy_new "$ready" "$3" || return 1
    fi
    [ -f "$3" ] && [ ! -L "$3" ] || return 1
    rm -f "$ready"
}

# Preview uses the same exact-name merge as apply. The two sorted streams
# allow repeated workbook rows and duplicate source names without building a
# cartesian product. All internal joins use row or group numbers, not cell text.
build_preview() {
    FM_DIR=$tmp awk -F '\t' '
        BEGIN { metrics=ENVIRON["FM_DIR"] "/metrics" }
        {
            if ($2!=group) {
                if ((getline line < metrics)!=1 || split(line,info,"\t")!=5 ||
                    info[1]!=$2 || info[2]<1 || info[3]=="" || info[4]<1 || info[5]<1) exit 1
                group=$2
                note=""
                if (info[2]>1) note="Multiple source files. See Source Files."
                else if (info[5]>1) note="Multiple destination folders."
                else if (info[4]>1) note="Repeated rows for one destination."
            }
            print $1 "\tMatched\t" note "\t" info[2] "\t" $3 "\t" info[3]
        }
        END { if ((getline line < metrics)!=0) exit 1 }
    ' "$tmp/bindings" > "$tmp/matched" || return 1
    sort -T "$tmp" -n -k1,1 "$tmp/early" "$tmp/matched" > "$tmp/review-status" || return 1
    FM_DIR=$tmp FM_TARGET=$target awk -F '\t' '
        function quoted(s) { gsub(/"/,"\"\"",s); return "\"" s "\"" }
        function unpack(s) {
            gsub(/%0A/,"\n",s)
            gsub(/%0D/,"\r",s)
            gsub(/%09/,"\t",s)
            gsub(/%25/,"%",s)
            return s
        }
        BEGIN {
            status_file=ENVIRON["FM_DIR"] "/review-status"
            target=ENVIRON["FM_TARGET"]
            progress=ENVIRON["FM_PROGRESS"]
            bom=sprintf("%c%c%c",239,187,191)
            print bom "\"Excel Row\",\"Status\",\"Remark\",\"Match File Name\",\"Source Count\",\"Business Type\",\"Business Number\",\"Folder ID\",\"Original File Name\",\"File Creation Time\",\"Planned Folder\",\"First Source Path\",\"Business Creation Time\""
        }
        {
            if (NF!=4 || (getline line < status_file)!=1 || split(line,info,"\t")<2 || info[1]!=$1) exit 1
            status=info[2]; reason=info[3]
            count=""; folder=""; path=""
            if (status=="Matched") {
                count=info[4]; folder=target "/" info[5]; path=info[6]
            } else if (status=="Not found") {
                count="0"; reason="No exact match. Check case and extension."
            } else if (status=="Move failed") status="Invalid"
            else if (status=="Mapping conflict") status="Conflict"
            else exit 1
            print quoted($1) "," quoted(status) "," quoted(reason) "," unpack($2) "," quoted(count) "," unpack($3) "," quoted(folder) "," quoted(path) "," unpack($4)
            if (progress!="" && NR%10000==0) {
                printf "Preparing preview | %d rows reviewed\n", NR > progress
                close(progress)
            }
        }
        END { if ((getline line < status_file)!=0) exit 1 }
    ' "$tmp/review" > "$tmp/preview.csv"
}

write_preview() {
    set_phase 'Preparing the preview in original row order'
    build_preview || die 1 'Cannot combine preview rows and source counts. No files were moved.'
    rm -f "$tmp/metrics" "$tmp/review" "$tmp/bindings" "$tmp/early" "$tmp/matched" "$tmp/review-status"
    set_phase 'Writing the preview report'
    publish_report "$tmp/preview.csv" 'Mapping Preview' "$result" ||
        die 1 'Cannot write the preview. Check permissions, space and the output path. No attachments were moved.'
    printf 'Preview report: %s\n' "$result"
    if [ "$output_format" = csv ]; then
        publish_report "$tmp/source-files.csv" 'Source Files' "$source_report" ||
            die 1 "The row preview was saved but the source inventory could not be written: $source_report"
        printf 'Source files report: %s\n' "$source_report"
    fi
}

# Status goes to stderr. The monitor never touches attachments or data streams.
phase='Starting'
monitor_pid=
transfer_log=

set_phase() {
    phase=$1
    printf '[Stage] %s\n' "$phase" >&2
    if [ -n "${FM_PROGRESS:-}" ]; then
        printf '%s\n' "$phase" > "$FM_PROGRESS" ||
            die 1 'Cannot update progress. Check space and permissions in the temporary directory.'
    fi
}

start_monitor() {
    [ "$heartbeat_seconds" != 0 ] || return 0
    FM_PROGRESS=$tmp/activity
    export FM_PROGRESS
    printf '%s\n' "$phase" > "$FM_PROGRESS" || die 1 'Cannot create the activity file.'
    parent_pid=$$
    (
        trap - 0
        sleeper=
        stop_sleep() {
            trap '' HUP INT TERM
            if [ -n "$sleeper" ]; then
                kill -TERM "$sleeper" 2>/dev/null || :
                wait "$sleeper" 2>/dev/null || :
            fi
            exit 0
        }
        trap stop_sleep TERM HUP INT
        last=$phase
        while :; do
            # wait is interruptible even if the interval is an hour. Do not
            # leave a sleeping child holding the caller's console or log open.
            sleep "$heartbeat_seconds" </dev/null >/dev/null 2>&1 &
            sleeper=$!
            wait "$sleeper" 2>/dev/null || exit 0
            sleeper=
            kill -0 "$parent_pid" 2>/dev/null || exit 0
            [ -f "$FM_PROGRESS" ] || exit 0
            if IFS= read -r current < "$FM_PROGRESS" && [ -n "$current" ]; then
                last=$current
            fi
            printf '[Running] %s | PID %s | %s\n' "$(date '+%H:%M:%S')" "$parent_pid" "$last" >&2 || exit 0
        done
    ) </dev/null >/dev/null &
    monitor_pid=$!
}

stop_monitor() {
    if [ -n "$monitor_pid" ]; then
        kill -TERM "$monitor_pid" 2>/dev/null || :
        wait "$monitor_pid" 2>/dev/null || :
        monitor_pid=
    fi
}

interrupted() {
    trap '' HUP INT TERM
    printf '[Interrupted] %s | %s | %s\n' "$1" "$mode" "$phase" >&2
    if [ -n "$transfer_log" ]; then
        printf 'Some files may have moved. Check the source, destinations and this log before retrying: %s\n' "$transfer_log" >&2
    else
        printf '%s\n' 'No attachment transfers started.' >&2
    fi
    exit "$2"
}

# Extract each workbook in a fresh directory so neither read can reuse
# intermediate XML, including styles and shared strings from another file.
check_readback() (
    mode=preview
    excel=$1
    tmp=$tmp/$3
    mkdir "$tmp" || die 1 'Cannot create the Excel verification directory.'
    xlsx_to_csv > "$tmp/reread.csv" || die 1 "Cannot reopen the sample $3 workbook."
    { printf '\357\273\277' && cat "$tmp/reread.csv"; } > "$tmp/actual.csv" || exit 1
    cmp -s "$2" "$tmp/actual.csv" || die 1 "The $3 workbook changed during the test."
)

# Exercise both preview worksheets using known rows, without reading the
# configured input or scanning real files. Only the explicit check runs this.
check_preview() (
    mode=preview
    tmp=$tmp/preview-test
    mkdir "$tmp" || exit 1
    target=$tmp/out
    for part in early valid folders bindings review metrics; do
        : > "$tmp/$part" || exit 1
    done
    printf '%s\n' 'GC_CTX_TYPE_CD,CTX_ID,STORED_FILE_NAME,FILE_CREATE_DATETIME,BUSINESS_CREATE_DATETIME' \
        'WO,001,one.pdf,2025-05-01,' 'EQ,002,two.pdf,2025-05-01,' 'PM,,bad.pdf,2025-05-01,2024-01-01' > "$tmp/input.csv" || exit 1
    printf 'one.pdf\t%s/one.pdf\nother.pdf\t%s/other.pdf\n' "$tmp" "$tmp" > "$tmp/sources" || exit 1
    read_records && prepare_rules && match_files > "$tmp/totals" && build_preview || exit 1
    awk -F, 'NR==2 && $2=="\"Matched\"" && index($0,"/NULL_DATE/WO/001") {a++}
             NR==3 && $2=="\"Not found\"" && !index($0,"/NULL_DATE/") {a++}
             NR==4 && $2=="\"Invalid\"" {a++}
             END {if (a!=3 || NR!=4) exit 1}' "$tmp/preview.csv" || exit 1
    awk -F, 'NR==2 && $1=="\"Matched\"" {a++}
             NR==3 && $1=="\"Unmatched\"" {a++}
             END {if (a!=2 || NR!=3) exit 1}' "$tmp/source-files.csv" || exit 1
    if has zip; then
        csv_to_xlsx "$tmp/preview.csv" "$tmp/check.xlsx" 'Mapping Preview' || exit 1
        if has unzip; then
            sheet='Mapping Preview'
            check_readback "$tmp/check.xlsx" "$tmp/preview.csv" rows || exit 1
            sheet='Source Files'
            check_readback "$tmp/check.xlsx" "$tmp/source-files.csv" inventory || exit 1
            printf '%s\n' 'Preview workbook (2 worksheets): OK'
        fi
    fi
)

# Probe the real AWK programs on private sample data. Never scan a user's
# source directory, create an archive lock, or call archive_files here.
check_pipeline() (
    tmp=$tmp_root/file-mapping-check.$$
    mkdir "$tmp" || die 1 'Cannot create a private folder for the self-test.'
    trap 'rm -rf "$tmp"' 0
    trap 'exit 1' HUP INT TERM
    TMPDIR=$tmp
    export TMPDIR
    file_column=
    id_column=
    sheet=
    check_mode=$mode
    if [ "$check_mode" = check ] && has unzip; then
        xlsx_to_csv || die 1 'AWK XLSX reader: FAILED. See the test stage above.'
        printf '%s\n' 'AWK XLSX reader: OK'
    fi
    # Ask the planners for output records, all restricted to the sample folder.
    mode=apply
    printf '%s\n' 'GC_CTX_TYPE_CD,CTX_ID,STORED_FILE_NAME,BUSINESS_NUMBER,BUSINESS_CREATE_DATETIME' \
        'WO,1001,example.pdf,W-01,2024-01-01' \
        'COC,1002,second.pdf,00037,2024-01-01' \
        'Term WO order,1003,third.pdf,T-03,2024-01-01' > "$tmp/input.csv" || exit 1
    for part in early valid actions bindings folders failures; do
        : > "$tmp/$part" || exit 1
    done
    read_records || die 1 'Check failed while parsing a sample row.'
    prepare_rules || die 1 'Check failed while preparing sample rules.'
    printf 'example.pdf\t%s/example.pdf\n' "$tmp" > "$tmp/sources" || exit 1
    match_files > "$tmp/counts" || die 1 'Check failed while matching sample names.'
    [ -s "$tmp/actions" ] || die 1 'A known sample file did not match.'
    IFS= read -r plan_folder < "$tmp/folders" || exit 1
    [ "$plan_folder" = '2024/WO/1001' ] || die 1 'Incorrect business year in sample folder.'
    printf '1\t1\t/check/2024/WO/1001/example.pdf\n1\t2\t/check/2024/WO/1001/example_2.pdf\n' > "$tmp/saved" || exit 1
    build_result || die 1 'Check failed while creating a sample result.'
    # The first sample has two paths, so its last field spans two lines.
    awk 'index($0,"\"WO\",\"1001\",\"\",")==1 {a++}
         index($0,"\"COC\",\"1002\",\"00037\",")==1 {a++}
         index($0,"\"Term WO order\",\"1003\",\"T-03\",")==1 {a++}
         END {if (a!=3) exit 1}' "$tmp/mapping.csv" ||
        die 1 'Incorrect business numbers in the sample mapping table.'
    IFS= read -r outcome < "$tmp/status" || exit 1
    [ "$outcome" = "2${tab}Mapped${tab}${tab}/check/2024/WO/1001/example.pdf${tab}/check/2024/WO/1001/example_2.pdf" ] ||
        die 1 'Incorrect sample status or destination paths.'
    if has zip; then
        # AIX must be able to remove and recreate the writer directory on the
        # second workbook, including when the first one has already succeeded.
        csv_to_xlsx "$tmp/mapping.csv" "$tmp/user.xlsx" 'Mapping Table' || die 1 'Mapping table write check failed.'
        csv_to_xlsx "$tmp/result.csv" "$tmp/internal.xlsx" Result || die 1 'Second Excel write check failed.'
    fi
    if has zip && has unzip; then
        check_readback "$tmp/user.xlsx" "$tmp/mapping.csv" mapping || exit 1
        check_readback "$tmp/internal.xlsx" "$tmp/result.csv" internal || exit 1
        if [ "$check_mode" = check ]; then
            printf '%s\n' 'XLSX write and read-back (2 workbooks): OK'
        fi
    fi
    if [ "$check_mode" = check ]; then
        check_preview || die 1 'Preview self-test failed. Check the diagnostics above.'
    fi
)

if [ "$mode" = check ]; then
    printf '%s\n' "$version"
    if [ -f "$config" ]; then printf 'Config: %s\n' "$config"; fi
    printf 'Shell and basic commands: OK\nExcel/CSV: %s\nSource: %s\nTarget: %s\n' "$excel" "$source_dir" "$target"
    printf 'Temp root: %s\nHeartbeat seconds: %s\n' "$tmp_root" "$heartbeat_seconds"
    if [ -d "$source_dir" ]; then
        physical_source=$(physical_dir "$source_dir") || die 1 'Cannot open source directory.'
        case $tmp_root/ in "$physical_source/"*) die 2 'Choose a temporary directory outside the source directory.' ;; esac
    fi
    for tool in unzip zip; do
        if has "$tool"; then printf '%s: OK\n' "$tool"
        else printf '%s: missing (CSV mode available)\n' "$tool"; fi
    done
    check_pipeline || die 1 'Check failed. Stop here.'
    printf '%s\n' 'Check passed. Run preview to check your files.'
    exit 0
fi
case $excel in
    *.[xX][lL][sS][xX]) input_format=xlsx
        has unzip || die 1 'XLSX input requires unzip. Export the worksheet as UTF-8 CSV and use --excel map.csv.' ;;
    *.[cC][sS][vV]) input_format=csv
        [ -z "$sheet" ] || die 2 'A CSV has no worksheets. Remove --sheet.' ;;
    *) die 2 'Input must be .xlsx or UTF-8 .csv.' ;;
esac
[ -f "$excel" ] && [ -r "$excel" ] && [ ! -L "$excel" ] || die 1 "Missing, unreadable or linked workbook: $excel"
excel_dir=$(physical_dir "$(dirname "$excel")") || exit 1
excel=$excel_dir/${excel##*/}
if [ "$mode" = report ]; then
    # Recovery needs only the workbook and the log, even if the files were moved.
    source_dir=$(future_dir "$source_dir") || die 1 'Invalid source path.'
else
    source_dir=$(physical_dir "$source_dir") || die 1 'Cannot open source directory.'
fi
target=$(future_dir "$target") || die 1 'Invalid target directory.'
[ "$source_dir" != / ] || die 2 'Choose a specific source directory.'
[ "$target" != / ] || die 2 'Choose a specific target directory.'
case $target/ in "$source_dir/"*) die 2 'Target must be outside the source directory.' ;; esac
if [ -z "$result" ]; then
    report_dir=$excel_dir
    if [ "$mode" = preview ]; then
        case $excel in "$source_dir"/*) die 2 'The input is inside the source. Use --result to place the preview outside it.' ;; esac
        report_prefix=file-mapping-preview
        output_format=xlsx
    else
        case $excel in "$source_dir"/*) report_dir=$target ;; esac
        report_prefix=file-mapping-result
        output_format=$input_format
    fi
    if [ "$output_format" = xlsx ] && ! has zip; then
        output_format=csv
        printf '%s\n' 'zip is unavailable. Reports will be UTF-8 CSV.' >&2
    fi
    result=$report_dir/$report_prefix-$(date '+%Y%m%d-%H%M%S')-$$.$output_format
else
    report_dir=$(future_dir "$(dirname "$result")") || die 2 'Invalid result directory.'
    result=$report_dir/${result##*/}
fi
case $result in
    *.[cC][sS][vV]) output_format=csv ;;
    *.[xX][lL][sS][xX]) output_format=xlsx
        has zip || die 1 'XLSX output requires zip. Specify --result batch01.csv for CSV output.' ;;
    *) die 2 'Result must end in .csv or .xlsx.' ;;
esac
case $result in "$source_dir"/*) die 2 'Result files must be outside the source directory.' ;; esac
stem=${result%.*}
mapping=${stem}_mapping_table.$output_format
log=${stem}_log.csv
check_output() {
    [ "$1" != "$excel" ] || die 2 'Report path conflicts with the input.'
    if exists "$1"; then die 1 "Output already exists: $1"; fi
}
check_output "$result"
if [ "$mode" = preview ]; then
    if [ "$output_format" = csv ]; then
        source_report=${stem}_source_files.csv
        check_output "$source_report"
    fi
else
    check_output "$mapping"
    if [ "$mode" = apply ]; then check_output "$log"; fi
fi
if [ "$mode" = report ]; then
    printf 'Mode: report (no file transfers)\nInput: %s\nOriginal log: %s\nResult: %s\n' "$excel" "$history_log" "$result"
elif [ "$mode" = preview ]; then
    printf 'Mode: preview\nInput: %s\nSource: %s\nTarget: %s\n' "$excel" "$source_dir" "$target"
else
    printf 'Mode: %s\nInput: %s\nSource: %s\nTarget: %s\nResult: %s\n' "$mode" "$excel" "$source_dir" "$target" "$result"
fi

printf 'Temp root: %s\nHeartbeat seconds: %s\n' "$tmp_root" "$heartbeat_seconds"
case $tmp_root/ in "$source_dir/"*) die 2 'Choose a temporary directory outside the source directory.' ;; esac
if [ "$mode" = apply ] && [ "$output_format" = xlsx ]; then
    set_phase 'Checking Excel output before archiving'
    check_pipeline || die 1 'Excel self-test failed. No attachments were moved.'
fi

tmp=$tmp_root/file-mapping.$$
mkdir "$tmp" || die 1 'Cannot create private temporary directory. Check TMPDIR and free space.'
lock=
stage=
cleanup() {
    exit_code=$?
    trap - 0
    trap '' HUP INT TERM
    stop_monitor
    if [ -n "$lock" ]; then rmdir "$lock" 2>/dev/null || :; fi
    if [ -n "$stage" ]; then rm -rf "$stage"; fi
    rm -rf "$tmp"
    exit "$exit_code"
}
trap cleanup 0
trap 'interrupted HUP 129' HUP
trap 'interrupted INT 130' INT
trap 'interrupted TERM 143' TERM
TMPDIR=$tmp
export TMPDIR
if [ "$mode" = apply ]; then
    mkdir "$source_dir/.file-mapping.lock" 2>/dev/null ||
        die 1 'Source is not writable or an archive job is already running (.file-mapping.lock).'
    lock=$source_dir/.file-mapping.lock
fi
start_monitor

if [ "$input_format" = xlsx ]; then
    set_phase 'Reading Excel worksheet'
    xlsx_to_csv > "$tmp/input.csv" || die 1 'Cannot read the selected worksheet. Try a UTF-8 CSV export.'
    rm -f "$tmp/xlsx-sheet.xml" "$tmp/xlsx-styles.xml" "$tmp/xlsx-strings.xml"
else
    set_phase 'Reading CSV input'
    cat "$excel" > "$tmp/input.csv" || die 1 'Cannot read input CSV.'
fi
for file in early valid actions bindings folders failures saved; do
    : > "$tmp/$file" || die 1 'Cannot write temporary files.'
done
if [ "$mode" = preview ]; then
    : > "$tmp/review" && : > "$tmp/metrics" || die 1 'Cannot initialize preview files.'
fi
set_phase 'Validating input rows'
if ! read_records; then
    if [ -s "$tmp/error" ]; then cat "$tmp/error" >&2; fi
    die 2 'Failed to read input records. Check headers, delimiter and encoding.'
fi
rm -f "$tmp/input.csv"
set_phase 'Sorting mapping rules and checking conflicts'
prepare_rules || die 1 'Cannot prepare mapping rules.'
rm -f "$tmp/valid" "$tmp/by-folder" "$tmp/by-name" "$tmp/ambiguous"
if [ "$mode" = report ]; then
    set_phase 'Reconciling records with the operation log'
    recover_records || die 1 'Cannot reconcile the log. Check the original workbook and columns. For older logs with both date columns use report --legacy-file-date. No attachments were moved.'
    rm -f "$tmp/events" "$tmp/replay"
else
    set_phase 'Scanning the source directory and subdirectories'
    scan_files || die 1 'Cannot finish the source scan.'
    rm -f "$tmp/files"
    set_phase 'Matching filenames'
    match_files || die 1 'Cannot finish matching.'
fi
rm -f "$tmp/rules" "$tmp/sources" "$tmp/folders" "$tmp/distinct"
mkdir -p "$report_dir" || die 1 'Cannot create the result directory.'
mkdir "$report_dir/.file-mapping-stage.$$" || die 1 'Cannot stage output files.'
stage=$report_dir/.file-mapping-stage.$$
if [ "$mode" = preview ]; then
    write_preview
    stop_monitor
    printf '%s\n' 'Preview finished. No files were moved.'
    exit 0
fi

if [ "$mode" = apply ]; then
    if [ -s "$tmp/actions" ]; then
        mkdir -p "$target" || die 1 'Cannot create target directory.'
    fi
    set -C
    exec 4>"$log" || die 1 'Cannot create operation log.'
    set +C
    printf '\357\273\277"Time","Identifier","File Name","Source","Destination","Status","Reason"\n' >&4 ||
        die 1 'Cannot write operation log.'
    printf 'Log: %s\n' "$log"
    set_phase 'Archiving attachments'
    transfer_log=$log
    archive_files || die 1 "Archive interrupted. Check $log before retrying."
    exec 4>&-
    on_error="Do not repeat apply. Keep the original input and rebuild reports with report --log \"$log\"."
else
    on_error='No attachments were moved. Keep the original input and log.'
fi
set_phase 'Combining results'
build_result || die 1 "Cannot combine row outcomes. $on_error"
set_phase 'Writing the user mapping table'
publish_report "$tmp/mapping.csv" 'Mapping Table' "$mapping" ||
    die 1 "Cannot publish the mapping table. $on_error"
printf 'Mapping table: %s\n' "$mapping"
set_phase 'Writing the internal result'
publish_report "$tmp/result.csv" Result "$result" ||
    die 1 "Cannot publish the internal result. $on_error"
printf 'Result: %s\n' "$result"
stop_monitor
IFS= read -r failures < "$tmp/nfailed" || die 1 'Cannot confirm final status.'
read -r mapped_rows missing_rows < "$tmp/counts" || die 1 'Cannot confirm row counts.'
if [ "$mode" = report ]; then
    printf 'Rows: %s mapped, %s without a matching log entry, %s failed or conflicting.\n' "$mapped_rows" "$missing_rows" "$failures"
else
    printf 'Rows: %s mapped, %s not found, %s failed or conflicting.\n' "$mapped_rows" "$missing_rows" "$failures"
fi
if [ "$failures" -gt 0 ]; then die 1 "$failures failed or conflicting rows. Review the result and log."; fi
if [ "$mode" = report ]; then
    printf '%s\n' 'Reports rebuilt. No files were moved.'
else
    printf '%s\n' 'Archive finished.'
fi

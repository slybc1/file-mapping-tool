#!/bin/sh
# POSIX sh launcher for the Java file mapping tool.

usage() {
    cat <<'USAGE'
Usage: sh run-file-mapping.sh [check | preview | apply] [options]
  check     Check the Java runtime and start the JAR in help mode.
  preview   Scan and report counts without moving files (default).
  apply     Archive files and write an XLSX result, CSV log and mapping table.

Share the five-column *_mapping_table.xlsx with end users.

Options for preview and apply:
  --excel FILE.xlsx   --source DIR          --target DIR
  --sheet NAME        --file-column NAME    --id-column NAME
  --result FILE.xlsx

Default locations relative to this script: map.xlsx, ../test1, ../testresult.
Optional mapping.conf overrides these locations. Command-line paths are
relative to your working directory. An explicit JAVA_CMD overrides the config.

Legacy syntax: sh run-file-mapping.sh --excel FILE.xlsx --source DIR --target DIR [options] [--apply]
USAGE
}

fail() {
    printf '%s\n' "$2" >&2
    exit "$1"
}

case ${1:-preview} in
    help|-h|--help) usage; exit 0 ;;
    check|preview|apply)
        mode=${1:-preview}
        if [ "$#" -gt 0 ]; then shift; fi
        ;;
    --*) mode=legacy ;;
    *) fail 2 "Unknown command: $1. Run sh run-file-mapping.sh --help." ;;
esac

script_dir=$(CDPATH= cd -P "$(dirname "$0")" && pwd -P) || exit 1
jar_path=$script_dir/file-mapping-aix.jar
config=$script_dir/mapping.conf
configured_java=
excel=map.xlsx
source_dir=../test1
target_dir=../testresult

# Read settings as literal text, including spaces. Never execute the file.
if [ -f "$config" ]; then
    [ -r "$config" ] || fail 1 "Cannot read $config"
    cr=$(printf '\r')
    while IFS= read -r line || [ -n "$line" ]; do
        line=${line%"$cr"}
        case $line in
            ''|'#'*) continue ;;
            JAVA_CMD=*) configured_java=${line#*=} ;;
            EXCEL=*) excel=${line#*=} ;;
            SOURCE=*) source_dir=${line#*=} ;;
            TARGET=*) target_dir=${line#*=} ;;
            *) fail 2 "Invalid setting in $config. Use JAVA_CMD, EXCEL, SOURCE or TARGET." ;;
        esac
    done < "$config" || fail 1 "Cannot read $config"
fi

java_command=${JAVA_CMD:-$configured_java}
if [ -z "$java_command" ]; then
    if [ -n "${JAVA_HOME:-}" ]; then
        java_command=$JAVA_HOME/bin/java
    else
        java_command=java
    fi
fi
case $java_command in
    */*) [ -f "$java_command" ] && [ -x "$java_command" ] ||
             fail 1 "Cannot run $java_command. Set JAVA_CMD to the Java executable." ;;
    *) command -v "$java_command" >/dev/null 2>&1 ||
           fail 1 "Java not found. Set JAVA_CMD to the Java executable." ;;
esac
[ -f "$jar_path" ] && [ -r "$jar_path" ] ||
    fail 1 "Place a readable file-mapping-aix.jar next to this script: $script_dir"

if [ "$mode" = legacy ]; then
    exec "$java_command" -jar "$jar_path" "$@"
fi

[ -n "$excel" ] && [ -n "$source_dir" ] && [ -n "$target_dir" ] ||
    fail 2 "EXCEL, SOURCE and TARGET must not be empty in $config."
case $excel in /*) ;; *) excel=$script_dir/$excel ;; esac
case $source_dir in /*) ;; *) source_dir=$script_dir/$source_dir ;; esac
case $target_dir in /*) ;; *) target_dir=$script_dir/$target_dir ;; esac

if [ "$mode" = check ]; then
    [ "$#" -eq 0 ] || fail 2 "The check command takes no options."
    printf 'Java: %s\nJAR: %s\n' "$java_command" "$jar_path"
    "$java_command" -version || exit 1
    "$java_command" -jar "$jar_path" --help >/dev/null || exit 1
    printf 'Excel: %s\nSource: %s\nTarget: %s\n' "$excel" "$source_dir" "$target_dir"
    printf '%s\n' 'Java and JAR startup OK. Run preview to check the workbook and source.'
    exit 0
fi

# Keep all user-supplied options intact for the Java argument validator.
for option in "$@"; do
    case $option in
        --apply) fail 2 "Use the apply command on its own, without --apply." ;;
        --excel) excel= ;;
        --source) source_dir= ;;
        --target) target_dir= ;;
    esac
done
if [ -n "$excel" ]; then set -- --excel "$excel" "$@"; fi
if [ -n "$source_dir" ]; then set -- --source "$source_dir" "$@"; fi
if [ -n "$target_dir" ]; then set -- --target "$target_dir" "$@"; fi
if [ "$mode" = apply ]; then
    set -- "$@" --apply
fi

exec "$java_command" -jar "$jar_path" "$@"

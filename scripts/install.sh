#!/bin/bash
# Install the Thunderbird MCP extension

set -euo pipefail

SCRIPT_DIR="$(cd "$(dirname "${BASH_SOURCE[0]}")" && pwd)"
PROJECT_DIR="$(dirname "$SCRIPT_DIR")"
DIST_DIR="$PROJECT_DIR/dist"
XPI_FILE="$DIST_DIR/thunderbird-mcp.xpi"
DEFAULT_PROFILE_FILE="$SCRIPT_DIR/default-profile"

DRY_RUN=0
PRINT_PROFILE=0
for arg in "$@"; do
    case "$arg" in
    --dry-run|-n)
        DRY_RUN=1
        ;;
    --print-profile)
        PRINT_PROFILE=1
        ;;
    esac
done

format_mtime() {
    local profile_dir="$1"

    if [[ "$(uname -s)" == "Darwin" ]]; then
        stat -f "%Sm" -t "%Y-%m-%d %H:%M:%S" "$profile_dir"
    else
        stat -c "%y" "$profile_dir" | cut -d'.' -f1
    fi
}

profile_size() {
    local profile_dir="$1"

    du -sh "$profile_dir" 2>/dev/null | awk '{print $1}'
}

linux_profile_dirs() {
    local snap_root="$HOME/snap/thunderbird"
    local snap_dirs=("$snap_root/current" "$snap_root/common")
    local revision root app_id

    printf '%s\n' "$HOME/.thunderbird"

    # Probe current and common first, then numeric Snap revisions newest first.
    while IFS= read -r revision; do
        snap_dirs+=("$revision")
    done < <(
        for revision in "$snap_root/"[0-9]*; do
            if [[ -d "$revision" && "${revision##*/}" != *[!0-9]* ]]; then
                printf '%s\n' "$revision"
            fi
        done | sort -Vr
    )
    for root in "${snap_dirs[@]}"; do
        printf '%s\n' "$root/.config/thunderbird" "$root/.thunderbird"
    done

    # Match the case-sensitive Flatpak application IDs in mcp-bridge.cjs.
    for app_id in org.mozilla.Thunderbird org.mozilla.thunderbird org.mozilla.thunderbird_esr \
        net.thunderbird.Thunderbird eu.betterbird.Betterbird; do
        root="$HOME/.var/app/$app_id"
        printf '%s\n' "$root/.thunderbird" "$root/.config/thunderbird"
    done
}

platform_profile_roots() {
    case "$(uname -s)" in
    Darwin)
        printf '%s\n' \
            "$HOME/Library/Thunderbird/Profiles" \
            "$HOME/Library/Application Support/Thunderbird/Profiles"
        ;;
    Linux)
        linux_profile_dirs
        ;;
    *)
        echo "Error: Unsupported platform: $(uname -s)" >&2
        exit 1
        ;;
    esac
}

platform_profile_config_dirs() {
    case "$(uname -s)" in
    Darwin)
        printf '%s\n' \
            "$HOME/Library/Thunderbird" \
            "$HOME/Library/Application Support/Thunderbird"
        ;;
    Linux)
        linux_profile_dirs
        ;;
    *)
        echo "Error: Unsupported platform: $(uname -s)" >&2
        exit 1
        ;;
    esac
}

emit_profile_if_valid() {
    local profile_dir="$1"

    if [[ -d "$profile_dir" && -f "$profile_dir/prefs.js" ]]; then
        echo "$profile_dir"
    fi
}

resolve_profile_path() {
    local config_dir="$1"
    local is_relative="$2"
    local profile_path="$3"

    if [[ "$is_relative" == "1" ]]; then
        echo "$config_dir/$profile_path"
    else
        echo "$profile_path"
    fi
}

find_profiles_from_ini() {
    local config_dir
    local ini_file

    while IFS= read -r config_dir; do
        ini_file="$config_dir/profiles.ini"
        if [[ -f "$ini_file" ]]; then
            parse_profiles_ini "$config_dir" "$ini_file"
        fi
    done < <(platform_profile_config_dirs)
}

parse_profiles_ini() {
    local config_dir="$1"
    local ini_file="$2"
    local in_profile=0
    local is_relative=""
    local profile_path=""
    local is_default=""
    local default_profiles=()
    local other_profiles=()
    local resolved_profile
    local line

    add_ini_profile() {
        if [[ "$in_profile" -eq 1 && -n "$profile_path" ]]; then
            resolved_profile="$(resolve_profile_path "$config_dir" "$is_relative" "$profile_path")"
            if [[ -d "$resolved_profile" && -f "$resolved_profile/prefs.js" ]]; then
                if [[ "$is_default" == "1" ]]; then
                    default_profiles+=("$resolved_profile")
                else
                    other_profiles+=("$resolved_profile")
                fi
            fi
        fi

        is_relative=""
        profile_path=""
        is_default=""
    }

    while IFS= read -r line || [[ -n "$line" ]]; do
        case "$line" in
        "[Profile"*"]")
            add_ini_profile
            in_profile=1
            ;;
        "["*"]")
            add_ini_profile
            in_profile=0
            ;;
        IsRelative=*)
            if [[ "$in_profile" -eq 1 ]]; then
                is_relative="${line#IsRelative=}"
            fi
            ;;
        Path=*)
            if [[ "$in_profile" -eq 1 ]]; then
                profile_path="${line#Path=}"
            fi
            ;;
        Default=*)
            if [[ "$in_profile" -eq 1 ]]; then
                is_default="${line#Default=}"
            fi
            ;;
        esac
    done <"$ini_file"

    add_ini_profile

    if [[ "${#default_profiles[@]}" -gt 0 ]]; then
        printf '%s\n' "${default_profiles[@]}"
    fi
    if [[ "${#other_profiles[@]}" -gt 0 ]]; then
        printf '%s\n' "${other_profiles[@]}"
    fi
}

find_profile_dirs() {
    local roots=()
    local root
    local profile
    local ini_profiles=()

    while IFS= read -r profile; do
        if [[ -z "$profile" ]]; then
            continue
        fi
        ini_profiles+=("$profile")
    done < <(find_profiles_from_ini)

    if [[ "${#ini_profiles[@]}" -gt 0 ]]; then
        printf '%s\n' "${ini_profiles[@]}"
        return
    fi

    while IFS= read -r root; do
        roots+=("$root")
    done < <(platform_profile_roots)

    for root in "${roots[@]}"; do
        if [[ ! -d "$root" ]]; then
            continue
        fi

        while IFS= read -r profile; do
            emit_profile_if_valid "$profile"
        done < <(
            find "$root" \
                -maxdepth 1 \
                -type d \
                \( -name "*.default-release" -o -name "*.default" \) |
                sort
        )

        while IFS= read -r profile; do
            emit_profile_if_valid "$profile"
        done < <(
            find "$root" \
                -maxdepth 1 \
                -type d \
                ! -path "$root" \
                ! -name "*.default-release" \
                ! -name "*.default" |
                sort
        )
    done
}

profile_is_available() {
    local candidate="$1"
    shift
    local profile

    for profile in "$@"; do
        if [[ "$profile" == "$candidate" ]]; then
            return 0
        fi
    done

    return 1
}

read_default_profile() {
    if [[ ! -f "$DEFAULT_PROFILE_FILE" ]]; then
        return 1
    fi

    head -n 1 "$DEFAULT_PROFILE_FILE"
}

save_default_profile() {
    local profile_dir="$1"

    if ! printf '%s\n' "$profile_dir" >"$DEFAULT_PROFILE_FILE"; then
        echo "Warning: Could not save default profile to $DEFAULT_PROFILE_FILE" >&2
    fi
}

prompt_for_profile() {
    local profiles=("$@")
    local index
    local choice

    if [[ ! -t 0 ]]; then
        echo "Error: Found multiple Thunderbird profiles and cannot prompt" \
            "in non-interactive mode." >&2
        echo "Run scripts/install.sh interactively once to choose and save a default profile." >&2
        exit 1
    fi

    echo "Found ${#profiles[@]} Thunderbird profiles:" >&2
    for index in "${!profiles[@]}"; do
        printf '  %d) %s  size=%s  modified=%s\n' \
            "$((index + 1))" \
            "${profiles[$index]}" \
            "$(profile_size "${profiles[$index]}")" \
            "$(format_mtime "${profiles[$index]}")" >&2
    done

    while true; do
        printf 'Select profile to install into [1-%d]: ' "${#profiles[@]}" >&2
        if ! read -r choice; then
            echo "Error: Could not read profile selection." >&2
            exit 1
        fi

        if [[ "$choice" =~ ^[0-9]+$ ]] &&
            ((choice >= 1)) &&
            ((choice <= ${#profiles[@]})); then
            printf '%s\n' "${profiles[$((choice - 1))]}"
            return
        fi

        echo "Invalid selection: $choice" >&2
    done
}

select_profile() {
    local selected
    if [[ "$#" -eq 1 ]]; then
        selected="$1"
    else
        selected="$(prompt_for_profile "$@")" || return 1
    fi

    if [[ "$DRY_RUN" -eq 0 && "$PRINT_PROFILE" -eq 0 ]]; then
        save_default_profile "$selected"
    fi
    printf '%s\n' "$selected"
}

# Find Thunderbird profile directory for the current platform.
find_profile() {
    local profiles=()
    local canonical_profiles=()
    local profile canonical default_profile

    default_profile="$(read_default_profile)" || default_profile=""
    while IFS= read -r profile; do
        if [[ "$profile" == "$default_profile" ]]; then
            printf '%s\n' "$profile"
            return
        fi
        canonical="$(CDPATH= cd -P -- "$profile" 2>/dev/null && pwd -P)" || canonical="$profile"
        if [[ "${#profiles[@]}" -gt 0 ]] && profile_is_available "$canonical" "${canonical_profiles[@]}"; then
            continue
        fi
        canonical_profiles+=("$canonical")
        profiles+=("$profile")
    done < <(find_profile_dirs)

    if [[ "${#profiles[@]}" -eq 0 ]]; then
        echo "Error: No Thunderbird profile found for $(uname -s)" >&2
        exit 1
    fi

    select_profile "${profiles[@]}"
}

# Build if needed for a real installation.
if [[ "$DRY_RUN" -eq 0 && "$PRINT_PROFILE" -eq 0 && ! -f "$XPI_FILE" ]]; then
    echo "Building extension first..."
    "$SCRIPT_DIR/build.sh"
fi

PROFILE_DIR="$(find_profile)"
if [[ "$PRINT_PROFILE" -eq 1 ]]; then
    printf '%s\n' "$PROFILE_DIR"
    exit 0
fi
if [[ "$DRY_RUN" -eq 1 ]]; then
    echo "Dry run: would install to profile: $PROFILE_DIR"
    exit 0
fi

EXTENSIONS_DIR="$PROFILE_DIR/extensions"

echo "Installing to profile: $PROFILE_DIR"

# Create extensions directory if needed
mkdir -p "$EXTENSIONS_DIR"

# Copy extension
echo "Warning: Re-running install.sh overwrites the AddonManager-managed file and can downgrade an auto-updated build; to bootstrap once, use Tools > Add-ons > Install from File, then let auto-update handle the rest."
cp "$XPI_FILE" "$EXTENSIONS_DIR/thunderbird-mcp@tkasperczyk.dev.xpi"

echo "Installed! Restart Thunderbird to activate."
echo ""
echo "To configure your MCP client, add to your MCP settings:"
echo "  thunderbird-mail: node $PROJECT_DIR/mcp-bridge.cjs"

#!/usr/bin/env bash

#mnspver: 1.0.6

set -euo pipefail

# fix-eset-vm.sh
# Migrates an existing Azure Ubuntu 24.04 VM to Trusted Launch with Secure Boot
# enabled and a custom ESET UEFI MOK certificate injected into the UEFI db.

SCRIPT_NAME="$(basename "$0")"
GALLERY_NAME="esetSecureBootGallery"
CERT_PATH="./eset_uefi.der"
API_VERSION="2024-03-03"
IMAGE_VER="1.0.0"
SAS_DURATION_SECONDS=7200

DRY_RUN=false
AUTO_YES=false
SOURCE_VM=""

# Runtime state tracked for EXIT cleanup
TMP_BODY_FILE=""
VM_RG=""
SNAP_NAME=""
SA_NAME=""
SNAP_SAS_ACTIVE=false

usage() {
  cat <<EOF
Usage: ./${SCRIPT_NAME} [--dry-run|-n] [--yes|-y] <SOURCE_VM_NAME>

Options:
  -n, --dry-run   Inspect the target VM and print planned actions without modifying anything.
  -y, --yes       Skip the interactive confirmation prompt in live mode.
  -h, --help      Show this help message and exit.
EOF
}

log() {
  printf '[%s] %s\n' "$(date -u '+%Y-%m-%dT%H:%M:%SZ')" "$*"
}

warn() {
  printf '[%s] WARNING: %s\n' "$(date -u '+%Y-%m-%dT%H:%M:%SZ')" "$*" >&2
}

die() {
  printf '[%s] ERROR: %s\n' "$(date -u '+%Y-%m-%dT%H:%M:%SZ')" "$*" >&2
  exit 1
}

cleanup_on_exit() {
  local exit_code=$?
  if [[ -n "$TMP_BODY_FILE" && -f "$TMP_BODY_FILE" ]]; then
    rm -f "$TMP_BODY_FILE"
  fi
  if [[ "$SNAP_SAS_ACTIVE" == "true" && -n "$SNAP_NAME" && -n "$VM_RG" ]]; then
    az snapshot revoke-access --resource-group "$VM_RG" --name "$SNAP_NAME" --output none 2>/dev/null || true
    SNAP_SAS_ACTIVE=false
  fi
  if [[ $exit_code -ne 0 ]]; then
    warn "Script aborted with exit code ${exit_code}."
    if [[ -n "$SNAP_NAME" || -n "$SA_NAME" ]]; then
      warn "Temporary Azure resources may still exist in resource group '${VM_RG}':"
      [[ -n "$SNAP_NAME" ]] && warn "  Snapshot        : ${SNAP_NAME}"
      [[ -n "$SA_NAME" ]]   && warn "  Storage Account : ${SA_NAME}"
    fi
  fi
}
trap cleanup_on_exit EXIT

while [[ $# -gt 0 ]]; do
  case "$1" in
    --dry-run|-n)
      DRY_RUN=true
      shift
      ;;
    --yes|-y)
      AUTO_YES=true
      shift
      ;;
    -h|--help)
      usage
      exit 0
      ;;
    -*)
      die "Unknown option '$1'. Run './${SCRIPT_NAME} --help' for usage."
      ;;
    *)
      if [[ -z "$SOURCE_VM" ]]; then
        SOURCE_VM="$1"
      else
        die "Unexpected extra argument '$1'. Run './${SCRIPT_NAME} --help' for usage."
      fi
      shift
      ;;
  esac
done

if [[ -z "$SOURCE_VM" ]]; then
  usage >&2
  exit 1
fi

for cmd in az jq base64; do
  command -v "$cmd" >/dev/null 2>&1 || die "Required tool not found in PATH: ${cmd}"
done

SUB_ID="$(az account show --query id -o tsv 2>/dev/null || true)"
[[ -n "$SUB_ID" ]] || die "No active Azure CLI session found. Run 'az login' first."
SUB_NAME="$(az account show --query name -o tsv 2>/dev/null || true)"

CERT_STATUS="MISSING"
CERT_SUBJECT="N/A"
CERT_BASE64=""
if [[ -f "$CERT_PATH" && -s "$CERT_PATH" ]]; then
  CERT_STATUS="FOUND ($(wc -c < "$CERT_PATH" | tr -d ' ') bytes)"
  CERT_BASE64="$(base64 -w 0 "$CERT_PATH" 2>/dev/null || base64 "$CERT_PATH" | tr -d '\r\n')"
  [[ -n "$CERT_BASE64" ]] || die "Failed to base64-encode '${CERT_PATH}'."
  if command -v openssl >/dev/null 2>&1; then
    CERT_SUBJECT="$(openssl x509 -inform DER -in "$CERT_PATH" -noout -subject 2>/dev/null || echo 'Unable to parse DER subject')"
  fi
elif [[ "$DRY_RUN" == "true" ]]; then
  warn "Certificate file not found or empty at '${CERT_PATH}' (live run would abort)."
else
  die "Certificate file not found or empty at '${CERT_PATH}'."
fi

log "Looking up source VM '${SOURCE_VM}' in subscription '${SUB_NAME}' (${SUB_ID})..."
VM_MATCHES_JSON="$(az vm list --query "[?name=='${SOURCE_VM}'].{name:name, rg:resourceGroup}" -o json)"
MATCH_COUNT="$(jq 'length' <<< "$VM_MATCHES_JSON")"

if [[ "$MATCH_COUNT" -eq 0 ]]; then
  die "Could not find VM '${SOURCE_VM}' in subscription '${SUB_ID}'."
elif [[ "$MATCH_COUNT" -gt 1 ]]; then
  MATCH_RGS="$(jq -r '.[].rg' <<< "$VM_MATCHES_JSON" | paste -sd ', ' -)"
  die "Multiple VMs named '${SOURCE_VM}' found across resource groups: ${MATCH_RGS}"
fi

VM_RG="$(jq -r '.[0].rg' <<< "$VM_MATCHES_JSON")"
GALLERY_RG="$VM_RG"

VM_JSON="$(az vm show --resource-group "$VM_RG" --name "$SOURCE_VM" -o json)"
LOCATION="$(jq -r '.location' <<< "$VM_JSON")"
VM_SIZE="$(jq -r '.hardwareProfile.vmSize' <<< "$VM_JSON")"
OS_DISK_ID="$(jq -r '.storageProfile.osDisk.managedDisk.id // empty' <<< "$VM_JSON")"
SOURCE_SEC_TYPE="$(jq -r '.securityProfile.securityType // "Standard"' <<< "$VM_JSON")"
SOURCE_ZONE="$(jq -r '.zones[0] // empty' <<< "$VM_JSON")"
DATA_DISK_COUNT="$(jq -r '.storageProfile.dataDisks | length' <<< "$VM_JSON")"
NIC_ID="$(jq -r '(.networkProfile.networkInterfaces[] | select(.primary == true) | .id) // .networkProfile.networkInterfaces[0].id // empty' <<< "$VM_JSON")"

[[ -n "$OS_DISK_ID" ]] || die "Could not determine managed OS disk ID for '${SOURCE_VM}'."
[[ -n "$NIC_ID" ]] || die "Could not determine primary NIC ID for '${SOURCE_VM}'."

DISK_JSON="$(az disk show --ids "$OS_DISK_ID" -o json)"
OS_DISK_SKU="$(jq -r '.sku.name // "Premium_LRS"' <<< "$DISK_JSON")"
OS_DISK_GEN="$(jq -r '.hyperVGeneration // "Unknown"' <<< "$DISK_JSON")"
OS_DISK_SIZE_GB="$(jq -r '.diskSizeGB // .diskSizeGb // "Unknown"' <<< "$DISK_JSON")"

NIC_JSON="$(az network nic show --ids "$NIC_ID" -o json)"
NIC_RG="$(jq -r '.resourceGroup' <<< "$NIC_JSON")"
NIC_NAME="$(jq -r '.name' <<< "$NIC_JSON")"
ACCEL_NET="$(jq -r '.enableAcceleratedNetworking // false' <<< "$NIC_JSON")"
NSG_ID="$(jq -r '.networkSecurityGroup.id // empty' <<< "$NIC_JSON")"

IPCONFIG_JSON="$(jq -c '(.ipConfigurations[] | select(.primary == true)) // .ipConfigurations[0]' <<< "$NIC_JSON")"
IPCONFIG_NAME="$(jq -r '.name // empty' <<< "$IPCONFIG_JSON")"
SUBNET_ID="$(jq -r '.subnet.id // empty' <<< "$IPCONFIG_JSON")"
PRIVATE_IP="$(jq -r '.privateIPAddress // empty' <<< "$IPCONFIG_JSON")"
PRIVATE_IP_ALLOC="$(jq -r '.privateIPAllocationMethod // "Dynamic"' <<< "$IPCONFIG_JSON")"
PUBLIC_IP_ID="$(jq -r '.publicIPAddress.id // empty' <<< "$IPCONFIG_JSON")"

[[ -n "$IPCONFIG_NAME" ]] || die "Could not determine IP configuration name on NIC '${NIC_NAME}'."
[[ -n "$SUBNET_ID" ]] || die "Could not determine subnet ID on NIC '${NIC_NAME}'."
[[ -n "$PRIVATE_IP" ]] || die "Could not determine private IP on NIC '${NIC_NAME}'."

# Target VM naming rule: insert 'ESET-' before trailing digits; fallback <SOURCE_VM>-ESET
if [[ "$SOURCE_VM" =~ ^(.*[^0-9])([0-9]+)$ ]]; then
  NEW_VM="${BASH_REMATCH[1]}ESET-${BASH_REMATCH[2]}"
else
  NEW_VM="${SOURCE_VM}-ESET"
fi

TS="$(date -u '+%Y%m%d%H%M%S')"
PLANNED_SNAP_NAME="${SOURCE_VM:0:50}-osdisk-snap-${TS}"
RAND_HEX="$(openssl rand -hex 8 2>/dev/null || printf '%05d%05d%05d' "$RANDOM" "$RANDOM" "$RANDOM")"
PLANNED_SA_NAME="esetvhd${RAND_HEX}"
PLANNED_SA_NAME="${PLANNED_SA_NAME:0:24}"
PLANNED_SA_NAME="${PLANNED_SA_NAME,,}"
VHD_BLOB_NAME="${SOURCE_VM}.vhd"

IMAGE_DEF_NAME="${NEW_VM,,}-img"

# Pre-flight existence checks
TARGET_VM_EXISTS="No"
if az vm show --resource-group "$VM_RG" --name "$NEW_VM" >/dev/null 2>&1; then
  TARGET_VM_EXISTS="Yes"
fi

GALLERY_EXISTS="No"
if az sig show --resource-group "$GALLERY_RG" --gallery-name "$GALLERY_NAME" >/dev/null 2>&1; then
  GALLERY_EXISTS="Yes"
fi

IMAGE_DEF_EXISTS="No"
IMAGE_DEF_SEC_TYPE=""
if [[ "$GALLERY_EXISTS" == "Yes" ]]; then
  IMAGE_DEF_JSON="$(az sig image-definition show --resource-group "$GALLERY_RG" --gallery-name "$GALLERY_NAME" --gallery-image-definition "$IMAGE_DEF_NAME" -o json 2>/dev/null || true)"
  if [[ -n "$IMAGE_DEF_JSON" ]]; then
    IMAGE_DEF_EXISTS="Yes"
    IMAGE_DEF_SEC_TYPE="$(jq -r '(.features // [] | map(select(.name == "SecurityType")) | .[0].value) // "Standard"' <<< "$IMAGE_DEF_JSON")"
  fi
fi

IMAGE_VER_EXISTS="No"
if [[ "$IMAGE_DEF_EXISTS" == "Yes" ]] && az sig image-version show --resource-group "$GALLERY_RG" --gallery-name "$GALLERY_NAME" --gallery-image-definition "$IMAGE_DEF_NAME" --gallery-image-version "$IMAGE_VER" >/dev/null 2>&1; then
  IMAGE_VER_EXISTS="Yes"
fi

cat <<EOF
--------------------------------------------------------------------------------
Mode           : $( [[ "$DRY_RUN" == "true" ]] && echo "DRY RUN (read-only, no changes will be made)" || echo "LIVE" )
Subscription   : ${SUB_NAME} (${SUB_ID})
Source VM      : ${SOURCE_VM} (${VM_RG} / ${LOCATION} / ${VM_SIZE} / zone=${SOURCE_ZONE:-none})
Target VM      : ${NEW_VM} (exists: ${TARGET_VM_EXISTS})
Security Type  : ${SOURCE_SEC_TYPE} -> TrustedLaunch (Secure Boot + vTPM)
Source OS Disk : ${OS_DISK_ID} (gen=${OS_DISK_GEN}, size=${OS_DISK_SIZE_GB}GB, sku=${OS_DISK_SKU})
Data Disks     : ${DATA_DISK_COUNT}
Source NIC     : ${NIC_RG}/${NIC_NAME} (ipconfig=${IPCONFIG_NAME}, accelNet=${ACCEL_NET})
Subnet ID      : ${SUBNET_ID}
Private IP     : ${PRIVATE_IP} (${PRIVATE_IP_ALLOC})
Public IP ID   : ${PUBLIC_IP_ID:-<none>}
NSG ID         : ${NSG_ID:-<none>}
Cert File      : ${CERT_PATH} -> ${CERT_STATUS}
Cert Subject   : ${CERT_SUBJECT}
Temp Snapshot  : ${PLANNED_SNAP_NAME}
Temp Storage   : ${PLANNED_SA_NAME} (container: vhds, blob: ${VHD_BLOB_NAME})
Gallery Image  : ${GALLERY_RG}/${GALLERY_NAME}/${IMAGE_DEF_NAME}/${IMAGE_VER} (gallery=${GALLERY_EXISTS}, def=${IMAGE_DEF_EXISTS}${IMAGE_DEF_SEC_TYPE:+[${IMAGE_DEF_SEC_TYPE}]}, ver=${IMAGE_VER_EXISTS})
--------------------------------------------------------------------------------
EOF

if [[ "$OS_DISK_GEN" != "V2" ]]; then
  warn "Source OS disk reports Hyper-V generation '${OS_DISK_GEN}'. Trusted Launch requires Generation V2."
fi
if [[ "$DATA_DISK_COUNT" -gt 0 ]]; then
  warn "Source VM has ${DATA_DISK_COUNT} attached data disk(s). Only the OS disk is migrated by this script."
fi
if [[ "$SOURCE_SEC_TYPE" == "TrustedLaunch" ]]; then
  warn "Source VM already reports securityType=TrustedLaunch."
fi

IMAGE_DEF_SEC_OK="Yes"
if [[ "$IMAGE_DEF_EXISTS" == "Yes" ]]; then
  case "$IMAGE_DEF_SEC_TYPE" in
    TrustedLaunchSupported|ConfidentialVmSupported|TrustedLaunchAndConfidentialVmSupported)
      IMAGE_DEF_SEC_OK="Yes"
      ;;
    *)
      IMAGE_DEF_SEC_OK="No"
      ;;
  esac
fi

if [[ "$DRY_RUN" == "true" ]]; then
  cat <<EOF

[DRY RUN] Planned actions:
  1. Snapshot OS disk '${OS_DISK_ID}' -> '${PLANNED_SNAP_NAME}' in '${VM_RG}' (${LOCATION}).
  2. Create temp Standard_LRS storage account '${PLANNED_SA_NAME}' + container 'vhds', grant read SAS on '${PLANNED_SNAP_NAME}', copy raw VHD '${VHD_BLOB_NAME}', wait for completion, and revoke SAS.
  3. Ensure Compute Gallery '${GALLERY_NAME}' exists in '${GALLERY_RG}' and ensure Specialized V2 TrustedLaunchSupported Linux image definition '${IMAGE_DEF_NAME}' exists.
  4. PUT image version '${IMAGE_VER}' via 'az rest' (api-version ${API_VERSION}) with MicrosoftUefiCertificateAuthorityTemplate + base64 '${CERT_PATH}' in UEFI db.
  5. Deallocate '${SOURCE_VM}' in '${VM_RG}', detach public IP (${PUBLIC_IP_ID:-none}), and release private IP '${PRIVATE_IP}' from NIC '${NIC_RG}/${NIC_NAME}'.
  6. Deploy '${NEW_VM}' in '${VM_RG}' (${VM_SIZE}, TrustedLaunch, Secure Boot + vTPM, --specialized) on subnet '${SUBNET_ID}' with private IP '${PRIVATE_IP}', public IP '${PUBLIC_IP_ID:-<none>}', and NSG '${NSG_ID:-<none>}'.
  7. Delete temporary snapshot '${PLANNED_SNAP_NAME}' and temporary storage account '${PLANNED_SA_NAME}'.

[DRY RUN] Complete. No changes were made.
EOF
  [[ "$TARGET_VM_EXISTS" == "Yes" ]] && warn "Target VM '${NEW_VM}' already exists in '${VM_RG}' (live run would abort)."
  [[ "$IMAGE_DEF_SEC_OK" == "No" ]] && warn "Existing image definition '${IMAGE_DEF_NAME}' has SecurityType='${IMAGE_DEF_SEC_TYPE}', which does not support UefiSettings (live run would abort; delete it first)."
  [[ "$IMAGE_VER_EXISTS" == "Yes" ]] && warn "Image version '${IMAGE_DEF_NAME}/${IMAGE_VER}' already exists (live run would abort)."
  exit 0
fi

# Live-run guards
[[ "$TARGET_VM_EXISTS" == "No" ]] || die "Target VM '${NEW_VM}' already exists in '${VM_RG}'. Aborting."
[[ "$IMAGE_DEF_SEC_OK" == "Yes" ]] || die "Existing image definition '${IMAGE_DEF_NAME}' has SecurityType='${IMAGE_DEF_SEC_TYPE}', which does not support UefiSettings. Delete it with 'az sig image-definition delete -g ${GALLERY_RG} -r ${GALLERY_NAME} -i ${IMAGE_DEF_NAME}' and re-run."
[[ "$IMAGE_VER_EXISTS" == "No" ]] || die "Image version '${IMAGE_DEF_NAME}/${IMAGE_VER}' already exists in '${GALLERY_NAME}'. Remove it before re-running."

if [[ "$AUTO_YES" != "true" ]]; then
  read -r -p "Continue? This will deallocate '${SOURCE_VM}' to transfer its IPs to '${NEW_VM}'. (y/N): " CONFIRM
  [[ "$CONFIRM" =~ ^[Yy]$ ]] || { echo "Aborted."; exit 0; }
fi

SNAP_NAME="$PLANNED_SNAP_NAME"
SA_NAME="$PLANNED_SA_NAME"

# 1. Snapshot source OS disk
log "[1/7] Creating snapshot '${SNAP_NAME}' from source OS disk..."
az snapshot create \
  --resource-group "$VM_RG" \
  --name "$SNAP_NAME" \
  --source "$OS_DISK_ID" \
  --location "$LOCATION" \
  --sku Standard_LRS \
  --output none

# 2. Create temporary storage account + 'vhds' container, grant SAS, copy VHD, revoke SAS
log "[2/7] Creating temporary storage account '${SA_NAME}' (Standard_LRS) and 'vhds' container..."
az storage account create \
  --resource-group "$VM_RG" \
  --name "$SA_NAME" \
  --location "$LOCATION" \
  --sku Standard_LRS \
  --kind StorageV2 \
  --allow-blob-public-access false \
  --output none

STORAGE_KEY="$(az storage account keys list \
  --resource-group "$VM_RG" \
  --account-name "$SA_NAME" \
  --query '[0].value' -o tsv)"
[[ -n "$STORAGE_KEY" ]] || die "Failed to retrieve storage key for '${SA_NAME}'."

SA_ID="$(az storage account show \
  --resource-group "$VM_RG" \
  --name "$SA_NAME" \
  --query id -o tsv)"

az storage container create \
  --name vhds \
  --account-name "$SA_NAME" \
  --account-key "$STORAGE_KEY" \
  --output none

log "[2/7] Granting read SAS on '${SNAP_NAME}' and copying VHD '${VHD_BLOB_NAME}'..."
SAS_URL="$(az snapshot grant-access \
  --resource-group "$VM_RG" \
  --name "$SNAP_NAME" \
  --duration-in-seconds "$SAS_DURATION_SECONDS" \
  --access-level Read \
  --query "accessSAS || accessSas" -o tsv)"
[[ -n "$SAS_URL" ]] || die "Failed to obtain SAS URL for snapshot '${SNAP_NAME}'."
SNAP_SAS_ACTIVE=true

az storage blob copy start \
  --account-name "$SA_NAME" \
  --account-key "$STORAGE_KEY" \
  --destination-container vhds \
  --destination-blob "$VHD_BLOB_NAME" \
  --source-uri "$SAS_URL" \
  --output none

while true; do
  COPY_JSON="$(az storage blob show \
    --account-name "$SA_NAME" \
    --account-key "$STORAGE_KEY" \
    --container-name vhds \
    --name "$VHD_BLOB_NAME" \
    --query "properties.copy.{status:status, progress:progress}" -o json)"
  COPY_STATUS="$(jq -r '.status // empty' <<< "$COPY_JSON")"
  COPY_PROG="$(jq -r '.progress // "unknown"' <<< "$COPY_JSON")"
  log "    Copy status: ${COPY_STATUS} (${COPY_PROG})"
  case "$COPY_STATUS" in
    success)
      break
      ;;
    pending)
      sleep 15
      ;;
    *)
      die "Blob copy entered unexpected status '${COPY_STATUS}'."
      ;;
  esac
done

log "[2/7] Revoking SAS on '${SNAP_NAME}'..."
az snapshot revoke-access --resource-group "$VM_RG" --name "$SNAP_NAME" --output none
SNAP_SAS_ACTIVE=false

VHD_URI="$(az storage blob url \
  --account-name "$SA_NAME" \
  --account-key "$STORAGE_KEY" \
  --container-name vhds \
  --name "$VHD_BLOB_NAME" \
  -o tsv)"

# 3. Ensure Compute Gallery exists in GALLERY_RG and create Specialized V2 TrustedLaunchSupported Linux image definition
if [[ "$GALLERY_EXISTS" == "No" ]]; then
  log "[3/7] Creating Compute Gallery '${GALLERY_NAME}' in '${GALLERY_RG}'..."
  az sig create \
    --resource-group "$GALLERY_RG" \
    --gallery-name "$GALLERY_NAME" \
    --location "$LOCATION" \
    --output none
else
  log "[3/7] Compute Gallery '${GALLERY_NAME}' already exists in '${GALLERY_RG}'."
fi

if [[ "$IMAGE_DEF_EXISTS" == "No" ]]; then
  log "[3/7] Creating Specialized V2 TrustedLaunchSupported Linux image definition '${IMAGE_DEF_NAME}'..."
  az sig image-definition create \
    --resource-group "$GALLERY_RG" \
    --gallery-name "$GALLERY_NAME" \
    --gallery-image-definition "$IMAGE_DEF_NAME" \
    --publisher "ESET-Custom" \
    --offer "Ubuntu2404" \
    --sku "$IMAGE_DEF_NAME" \
    --os-type Linux \
    --os-state Specialized \
    --hyper-v-generation V2 \
    --features "SecurityType=TrustedLaunchSupported" \
    --location "$LOCATION" \
    --output none
else
  log "[3/7] Image definition '${IMAGE_DEF_NAME}' already exists (SecurityType=${IMAGE_DEF_SEC_TYPE})."
fi

# 4. Build image version 1.0.0 with custom ESET UEFI signature via az rest
log "[4/7] Building image version '${IMAGE_VER}' with '${CERT_PATH}' injected into UEFI db..."
TMP_BODY_FILE="$(mktemp)"
jq -n \
  --arg location "$LOCATION" \
  --arg vhdUri "$VHD_URI" \
  --arg saId "$SA_ID" \
  --arg certB64 "$CERT_BASE64" \
  '{
    location: $location,
    properties: {
      publishingProfile: {
        replicaCount: 1,
        excludeFromLatest: false,
        targetRegions: [
          {
            name: $location,
            regionalReplicaCount: 1,
            storageAccountType: "Standard_LRS"
          }
        ]
      },
      storageProfile: {
        osDiskImage: {
          hostCaching: "ReadWrite",
          source: {
            uri: $vhdUri,
            storageAccountId: $saId
          }
        }
      },
      securityProfile: {
        uefiSettings: {
          signatureTemplateNames: [
            "MicrosoftUefiCertificateAuthorityTemplate"
          ],
          additionalSignatures: {
            db: [
              {
                type: "x509",
                value: [
                  $certB64
                ]
              }
            ]
          }
        }
      }
    }
  }' > "$TMP_BODY_FILE"

az rest \
  --method put \
  --url "https://management.azure.com/subscriptions/${SUB_ID}/resourceGroups/${GALLERY_RG}/providers/Microsoft.Compute/galleries/${GALLERY_NAME}/images/${IMAGE_DEF_NAME}/versions/${IMAGE_VER}?api-version=${API_VERSION}" \
  --headers "Content-Type=application/json" \
  --body "@${TMP_BODY_FILE}" \
  --output none

while true; do
  IMG_STATE="$(az sig image-version show \
    --resource-group "$GALLERY_RG" \
    --gallery-name "$GALLERY_NAME" \
    --gallery-image-definition "$IMAGE_DEF_NAME" \
    --gallery-image-version "$IMAGE_VER" \
    --query provisioningState -o tsv)"
  log "    Image build state: ${IMG_STATE}"
  case "$IMG_STATE" in
    Succeeded)
      break
      ;;
    Creating|Updating|Accepted)
      sleep 20
      ;;
    *)
      die "Image version build entered unexpected state '${IMG_STATE}'."
      ;;
  esac
done

IMAGE_ID="/subscriptions/${SUB_ID}/resourceGroups/${GALLERY_RG}/providers/Microsoft.Compute/galleries/${GALLERY_NAME}/images/${IMAGE_DEF_NAME}/versions/${IMAGE_VER}"

# 5. Deallocate source VM, detach public IP (if any), and release private IP on old NIC
log "[5/7] Deallocating source VM '${SOURCE_VM}'..."
az vm deallocate --resource-group "$VM_RG" --name "$SOURCE_VM" --output none

if [[ -n "$PUBLIC_IP_ID" ]]; then
  log "[5/7] Detaching public IP from old NIC '${NIC_RG}/${NIC_NAME}'..."
  az network nic ip-config update \
    --resource-group "$NIC_RG" \
    --nic-name "$NIC_NAME" \
    --name "$IPCONFIG_NAME" \
    --public-ip-address null \
    --output none
fi

log "[5/7] Clearing static private IP on old NIC '${NIC_RG}/${NIC_NAME}'..."
az network nic ip-config update \
  --resource-group "$NIC_RG" \
  --nic-name "$NIC_NAME" \
  --name "$IPCONFIG_NAME" \
  --set privateIPAllocationMethod=Dynamic \
  --remove privateIPAddress \
  --output none 2>/dev/null || \
az network nic ip-config update \
  --resource-group "$NIC_RG" \
  --nic-name "$NIC_NAME" \
  --name "$IPCONFIG_NAME" \
  --set privateIPAllocationMethod=Dynamic \
  --output none

OLD_NIC_IP="$(az network nic ip-config show \
  --resource-group "$NIC_RG" \
  --nic-name "$NIC_NAME" \
  --name "$IPCONFIG_NAME" \
  --query privateIPAddress -o tsv 2>/dev/null || true)"

if [[ "$OLD_NIC_IP" == "$PRIVATE_IP" ]]; then
  if [[ "$SUBNET_ID" =~ /resourceGroups/([^/]+)/providers/Microsoft\.Network/virtualNetworks/([^/]+)/subnets/([^/]+)$ ]]; then
    VNET_RG="${BASH_REMATCH[1]}"
    VNET_NAME="${BASH_REMATCH[2]}"
    SUBNET_NAME="${BASH_REMATCH[3]}"
    ALT_IP="$(az network vnet subnet list-available-ips \
      --resource-group "$VNET_RG" \
      --vnet-name "$VNET_NAME" \
      --name "$SUBNET_NAME" \
      --query '[0]' -o tsv)"
    [[ -n "$ALT_IP" ]] || die "Old NIC '${NIC_NAME}' still holds '${PRIVATE_IP}' and no free IP was returned for subnet '${SUBNET_NAME}'."
    log "[5/7] Shifting old NIC '${NIC_NAME}' to temporary IP '${ALT_IP}' so Azure releases '${PRIVATE_IP}'..."
    az network nic ip-config update \
      --resource-group "$NIC_RG" \
      --nic-name "$NIC_NAME" \
      --name "$IPCONFIG_NAME" \
      --private-ip-address "$ALT_IP" \
      --output none
    az network nic ip-config update \
      --resource-group "$NIC_RG" \
      --nic-name "$NIC_NAME" \
      --name "$IPCONFIG_NAME" \
      --set privateIPAllocationMethod=Dynamic \
      --output none
  else
    die "Old NIC '${NIC_NAME}' still holds '${PRIVATE_IP}' and subnet ID '${SUBNET_ID}' could not be parsed."
  fi
fi

# 6. Deploy new VM with TrustedLaunch, Secure Boot + vTPM, --specialized, and transferred networking
log "[6/7] Deploying '${NEW_VM}' with TrustedLaunch + Secure Boot + vTPM on IP '${PRIVATE_IP}'..."
CREATE_ARGS=(
  --resource-group "$VM_RG"
  --name "$NEW_VM"
  --location "$LOCATION"
  --image "$IMAGE_ID"
  --size "$VM_SIZE"
  --security-type TrustedLaunch
  --enable-secure-boot true
  --enable-vtpm true
  --specialized
  --subnet "$SUBNET_ID"
  --private-ip-address "$PRIVATE_IP"
)

if [[ -n "$PUBLIC_IP_ID" ]]; then
  CREATE_ARGS+=(--public-ip-address "$PUBLIC_IP_ID")
else
  CREATE_ARGS+=(--public-ip-address "")
fi

if [[ -n "$NSG_ID" ]]; then
  CREATE_ARGS+=(--nsg "$NSG_ID")
else
  CREATE_ARGS+=(--nsg "")
fi

case "$OS_DISK_SKU" in
  Standard_LRS|StandardSSD_LRS|Premium_LRS|StandardSSD_ZRS|Premium_ZRS)
    CREATE_ARGS+=(--storage-sku "$OS_DISK_SKU")
    ;;
esac

if [[ -n "$SOURCE_ZONE" ]]; then
  CREATE_ARGS+=(--zone "$SOURCE_ZONE")
fi

if [[ "$ACCEL_NET" == "true" ]]; then
  CREATE_ARGS+=(--accelerated-networking true)
fi

az vm create "${CREATE_ARGS[@]}" --query "{name:name, privateIp:privateIpAddress, publicIp:publicIpAddress, state:powerState}" -o table

# 7. Clean up temporary snapshot and temporary storage account
log "[7/7] Cleaning up temporary snapshot '${SNAP_NAME}' and storage account '${SA_NAME}'..."
az snapshot delete --resource-group "$VM_RG" --name "$SNAP_NAME" --output none
SNAP_NAME=""

az storage account delete --resource-group "$VM_RG" --name "$SA_NAME" --yes --output none
SA_NAME=""

log "DONE! '${NEW_VM}' is running with Trusted Launch + Secure Boot + ESET UEFI db signature."
log "Reminder: SSH in to verify 'mokutil --sb-state', 'mokutil --db | grep -i -C 5 "Custom MOK\|ESET"', 'sudo systemctl status efs', 'lsmod | grep eset' and update hostname if needed."
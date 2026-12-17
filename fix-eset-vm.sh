#!/usr/bin/env bash

#MNSPVER = 1.0.2
set -euo pipefail

# --- Configuration (adjust if needed) ---
GALLERY_NAME="esetSecureBootGallery"
CERT_PATH="./eset_uefi.der"          # Path to your ESET UEFI .der certificate in Cloud Shell
API_VERSION="2024-03-03"
# ----------------------------------------

DRY_RUN=false
SOURCE_VM=""

for arg in "$@"; do
  case "$arg" in
    --dry-run|-n)
      DRY_RUN=true
      ;;
    -h|--help)
      echo "Usage: $0 [--dry-run|-n] <SOURCE_VM_NAME>"
      exit 0
      ;;
    -*)
      echo "ERROR: Unknown option '$arg'"
      echo "Usage: $0 [--dry-run|-n] <SOURCE_VM_NAME>"
      exit 1
      ;;
    *)
      if [[ -z "$SOURCE_VM" ]]; then
        SOURCE_VM="$arg"
      else
        echo "ERROR: Unexpected extra argument '$arg'"
        echo "Usage: $0 [--dry-run|-n] <SOURCE_VM_NAME>"
        exit 1
      fi
      ;;
  esac
done

if [[ -z "$SOURCE_VM" ]]; then
  echo "Usage: $0 [--dry-run|-n] <SOURCE_VM_NAME>"
  exit 1
fi

if [[ ! -f "$CERT_PATH" ]]; then
  if [[ "$DRY_RUN" == true ]]; then
    echo "WARNING: Certificate file not found at $CERT_PATH (would fail in a real run)"
    CERT_BASE64="<MISSING_CERT_BASE64>"
  else
    echo "ERROR: Certificate file not found at $CERT_PATH"
    exit 1
  fi
else
  CERT_BASE64=$(base64 -w0 "$CERT_PATH")
fi

SUB_ID=$(az account show --query id -o tsv)

echo "==> Looking up source VM: $SOURCE_VM ..."
VM_RG=$(az vm list --query "[?name=='$SOURCE_VM'].resourceGroup | [0]" -o tsv)
if [[ -z "$VM_RG" ]]; then
  echo "ERROR: Could not find VM '$SOURCE_VM' in current subscription."
  exit 1
fi

GALLERY_RG="$VM_RG"

LOCATION=$(az vm show -g "$VM_RG" -n "$SOURCE_VM" --query location -o tsv)
VM_SIZE=$(az vm show -g "$VM_RG" -n "$SOURCE_VM" --query hardwareProfile.vmSize -o tsv)
OS_DISK_ID=$(az vm show -g "$VM_RG" -n "$SOURCE_VM" --query storageProfile.osDisk.managedDisk.id -o tsv)
NIC_ID=$(az vm show -g "$VM_RG" -n "$SOURCE_VM" --query "networkProfile.networkInterfaces[0].id" -o tsv)

# Read network settings from the source NIC
NIC_RG=$(az network nic show --ids "$NIC_ID" --query resourceGroup -o tsv)
NIC_NAME=$(az network nic show --ids "$NIC_ID" --query name -o tsv)
IPCONFIG_NAME=$(az network nic show --ids "$NIC_ID" --query "ipConfigurations[0].name" -o tsv)
SUBNET_ID=$(az network nic show --ids "$NIC_ID" --query "ipConfigurations[0].subnet.id" -o tsv)
PRIVATE_IP=$(az network nic show --ids "$NIC_ID" --query "ipConfigurations[0].privateIPAddress" -o tsv)
PUBLIC_IP_ID=$(az network nic show --ids "$NIC_ID" --query "ipConfigurations[0].publicIPAddress.id" -o tsv)
NSG_ID=$(az network nic show --ids "$NIC_ID" --query "networkSecurityGroup.id" -o tsv)

# Auto-generate target VM name: MNSP-GLPI-01 -> MNSP-GLPI-ESET-01
if [[ "$SOURCE_VM" =~ ^(.+)-([0-9]+)$ ]]; then
  NEW_VM="${BASH_REMATCH[1]}-ESET-${BASH_REMATCH[2]}"
else
  NEW_VM="${SOURCE_VM}-ESET"
fi

TS=$(date +%Y%m%d%H%M)
SNAP_NAME="${SOURCE_VM}-osdisk-snap-${TS}"
SA_NAME="esetvhd${RANDOM}${RANDOM}"
SA_NAME="${SA_NAME:0:24}"
SA_NAME=$(echo "$SA_NAME" | tr '[:upper:]' '[:lower:]')
IMAGE_DEF_NAME=$(echo "${NEW_VM}-img" | tr '[:upper:]' '[:lower:]')
IMAGE_VER="1.0.0"

echo "------------------------------------------------------------"
echo "Mode           : $( [[ "$DRY_RUN" == true ]] && echo "DRY RUN (no changes will be made)" || echo "LIVE" )"
echo "Source VM      : $SOURCE_VM ($VM_RG / $LOCATION / $VM_SIZE)"
echo "Target VM      : $NEW_VM"
echo "Source OS Disk : $OS_DISK_ID"
echo "Source NIC     : $NIC_NAME ($NIC_RG / ipconfig:$IPCONFIG_NAME)"
echo "Subnet ID      : $SUBNET_ID"
echo "Private IP     : $PRIVATE_IP"
echo "Public IP ID   : ${PUBLIC_IP_ID:-<none>}"
echo "NSG ID         : ${NSG_ID:-<none>}"
echo "Cert File      : $CERT_PATH"
echo "Temp Storage   : $SA_NAME"
echo "Temp Snapshot  : $SNAP_NAME"
echo "Gallery Image  : $GALLERY_RG / $GALLERY_NAME / $IMAGE_DEF_NAME / $IMAGE_VER"
echo "------------------------------------------------------------"

if [[ "$DRY_RUN" == true ]]; then
  echo ""
  echo "[DRY RUN] Planned actions:"
  echo "  1. Snapshot OS disk '$OS_DISK_ID' -> '$SNAP_NAME' in '$VM_RG' ($LOCATION)"
  echo "  2. Create temp storage account '$SA_NAME' (Standard_LRS), container 'vhds', copy raw VHD '${SOURCE_VM}.vhd', revoke snapshot SAS"
  echo "  3. Ensure Compute Gallery '$GALLERY_NAME' exists in '$GALLERY_RG', then create image definition '$IMAGE_DEF_NAME' (Linux, Specialized, V2, TrustedLaunch)"
  echo "  4. Build image version '$IMAGE_VER' from VHD blob with '$CERT_PATH' injected into UEFI db"
  echo "  5. Deallocate '$SOURCE_VM' in '$VM_RG', detach public IP (${PUBLIC_IP_ID:-none}), clear static private IP '$PRIVATE_IP' from NIC '$NIC_NAME'"
  echo "  6. Deploy '$NEW_VM' in '$VM_RG' ($VM_SIZE, TrustedLaunch, Secure Boot + vTPM) on subnet '$SUBNET_ID' with private IP '$PRIVATE_IP'${PUBLIC_IP_ID:+ and public IP '$PUBLIC_IP_ID'}${NSG_ID:+ and NSG '$NSG_ID'}"
  echo "  7. Delete temp snapshot '$SNAP_NAME' and temp storage account '$SA_NAME'"
  echo ""
  echo "[DRY RUN] Complete. No changes were made."
  exit 0
fi

read -r -p "Continue? This will stop $SOURCE_VM to transfer its IPs. (y/N): " CONFIRM
[[ "$CONFIRM" =~ ^[Yy]$ ]] || { echo "Aborted."; exit 0; }

# 1. Create snapshot of source OS disk
echo "==> [1/7] Creating snapshot $SNAP_NAME ..."
az snapshot create -g "$VM_RG" -n "$SNAP_NAME" --source "$OS_DISK_ID" --location "$LOCATION" -o none

# 2. Grant Read SAS and copy raw VHD to temporary storage account
echo "==> [2/7] Creating temporary storage account $SA_NAME and copying VHD ..."
az storage account create -g "$VM_RG" -n "$SA_NAME" -l "$LOCATION" --sku Standard_LRS -o none
az storage container create --account-name "$SA_NAME" -n "vhds" --auth-mode key -o none

SAS_URL=$(az snapshot grant-access -g "$VM_RG" -n "$SNAP_NAME" --duration-in-seconds 7200 --access-level Read --query accessSAS -o tsv)
az storage blob copy start --account-name "$SA_NAME" --destination-container "vhds" --destination-blob "${SOURCE_VM}.vhd" --source-uri "$SAS_URL" --auth-mode key -o none

while true; do
  STATUS=$(az storage blob show --account-name "$SA_NAME" -c "vhds" -n "${SOURCE_VM}.vhd" --query "properties.copy.status" -o tsv --auth-mode key)
  PROG=$(az storage blob show --account-name "$SA_NAME" -c "vhds" -n "${SOURCE_VM}.vhd" --query "properties.copy.progress" -o tsv --auth-mode key)
  echo "    Copy status: $STATUS ($PROG)"
  [[ "$STATUS" == "success" ]] && break
  if [[ "$STATUS" == "failed" \vert{}\vert{} "$STATUS" == "aborted" ]]; then
    echo "ERROR: Blob copy $STATUS"
    exit 1
  fi
  sleep 30
done

az snapshot revoke-access -g "$VM_RG" -n "$SNAP_NAME" -o none
SA_ID=$(az storage account show -g "$VM_RG" -n "$SA_NAME" --query id -o tsv)
VHD_URI="https://${SA_NAME}.blob.core.windows.net/vhds/${SOURCE_VM}.vhd"

# 3. Ensure Compute Gallery exists in VM's resource group and create image definition
echo "==> [3/7] Ensuring Compute Gallery $GALLERY_NAME exists in$GALLERY_RG ..."
if ! az sig show -g "$GALLERY_RG" -r "$GALLERY_NAME" &>/dev/null; then
  az sig create -g "$GALLERY_RG" -r "$GALLERY_NAME" --location "$LOCATION" -o none
fi

echo "    Creating image definition $IMAGE_DEF_NAME ..."
az sig image-definition create \
  -g "$GALLERY_RG" \
  -r "$GALLERY_NAME" \
  -i "$IMAGE_DEF_NAME" \
  --publisher "ESET-Custom" \
  --offer "Ubuntu2404" \
  --sku "$IMAGE_DEF_NAME" \
  --os-type Linux \
  --os-state Specialized \
  --hyper-v-generation V2 \
  --features SecurityType=TrustedLaunch \
  --location "$LOCATION" -o none

# 4. Build image version 1.0.0 with eset_uefi.der injected
echo "==> [4/7] Building image version $IMAGE_VER with ESET UEFI signature ..."
az rest --method put \
  --url "
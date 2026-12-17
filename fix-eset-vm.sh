#!/usr/bin/env bash

# MNSPVER = 1.0.1

set -euo pipefail

# --- Configuration (adjust if needed) ---
GALLERY_RG="RG-ESET-01"
GALLERY_NAME="esetSecureBootGallery"
CERT_PATH="./eset_uefi.der"          # Path to your ESET UEFI .der certificate in Cloud Shell
API_VERSION="2024-03-03"
# ----------------------------------------

if [[ $# -ne 1 ]]; then
  echo "Usage: $0 <SOURCE_VM_NAME>"
  exit 1
fi

SOURCE_VM="$1"

if [[ ! -f "$CERT_PATH" ]]; then
  echo "ERROR: Certificate file not found at $CERT_PATH"
  exit 1
fi

SUB_ID=$(az account show --query id -o tsv)
CERT_BASE64=$(base64 -w0 "$CERT_PATH")

echo "==> Looking up source VM: $SOURCE_VM ..."
VM_RG=$(az vm list --query "[?name=='$SOURCE_VM'].resourceGroup | [0]" -o tsv)
if [[ -z "$VM_RG" ]]; then
  echo "ERROR: Could not find VM '$SOURCE_VM' in current subscription."
  exit 1
fi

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
echo "Source VM      : $SOURCE_VM ($VM_RG / $LOCATION / $VM_SIZE)"
echo "Target VM      : $NEW_VM"
echo "Subnet ID      : $SUBNET_ID"
echo "Private IP     : $PRIVATE_IP"
echo "Public IP ID   : ${PUBLIC_IP_ID:-<none>}"
echo "Temp Storage   : $SA_NAME"
echo "Gallery Image  : $GALLERY_NAME / $IMAGE_DEF_NAME / $IMAGE_VER"
echo "------------------------------------------------------------"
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
  if [[ "$STATUS" == "failed" || "$STATUS" == "aborted" ]]; then
    echo "ERROR: Blob copy $STATUS"
    exit 1
  fi
  sleep 30
done

az snapshot revoke-access -g "$VM_RG" -n "$SNAP_NAME" -o none
SA_ID=$(az storage account show -g "$VM_RG" -n "$SA_NAME" --query id -o tsv)
VHD_URI="https://${SA_NAME}.blob.core.windows.net/vhds/${SOURCE_VM}.vhd"

# 3. Create image definition in Compute Gallery
echo "==> [3/7] Creating image definition $IMAGE_DEF_NAME ..."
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
  --url "https://management.azure.com/subscriptions/$SUB_ID/resourceGroups/$GALLERY_RG/providers/Microsoft.Compute/galleries/$GALLERY_NAME/images/$IMAGE_DEF_NAME/versions/$IMAGE_VER?api-version=$API_VERSION" \
  --body "{\"location\":\"$LOCATION\",\"properties\":{\"storageProfile\":{\"osDiskImage\":{\"source\":{\"storageAccountId\":\"$SA_ID\",\"uri\":\"$VHD_URI\"}}},\"securityProfile\":{\"uefiSettings\":{\"signatureTemplateNames\":[\"MicrosoftUefiCertificateAuthorityTemplate\"],\"additionalSignatures\":{\"db\":[{\"type\":\"x509\",\"value\":[\"$CERT_BASE64\"]}]}}}}}" \
  -o none

while true; do
  STATE=$(az sig image-version show -g "$GALLERY_RG" -r "$GALLERY_NAME" -i "$IMAGE_DEF_NAME" -e "$IMAGE_VER" --query provisioningState -o tsv)
  echo "    Image build state: $STATE"
  [[ "$STATE" == "Succeeded" ]] && break
  if [[ "$STATE" == "Failed" ]]; then
    echo "ERROR: Image version build failed."
    exit 1
  fi
  sleep 30
done

IMAGE_ID="/subscriptions/$SUB_ID/resourceGroups/$GALLERY_RG/providers/Microsoft.Compute/galleries/$GALLERY_NAME/images/$IMAGE_DEF_NAME/versions/$IMAGE_VER"

# 5. Stop source VM and free its private/public IP on the old NIC
echo "==> [5/7] Deallocating $SOURCE_VM and releasing its IPs for transfer ..."
az vm deallocate -g "$VM_RG" -n "$SOURCE_VM" -o none

# Move old NIC to a temporary dynamic IP and detach Public IP so Azure frees them
if [[ -n "$PUBLIC_IP_ID" ]]; then
  az network nic ip-config update -g "$NIC_RG" --nic-name "$NIC_NAME" -n "$IPCONFIG_NAME" --remove publicIpAddress -o none
fi
az network nic ip-config update -g "$NIC_RG" --nic-name "$NIC_NAME" -n "$IPCONFIG_NAME" --private-ip-address-version IPv4 --private-ip-address "" -o none

# 6. Deploy the new VM with the exact same subnet, private IP, public IP, and NSG
echo "==> [6/7] Deploying $NEW_VM with Private IP $PRIVATE_IP ..."
CREATE_ARGS=(
  -g "$VM_RG"
  -n "$NEW_VM"
  -l "$LOCATION"
  --image "$IMAGE_ID"
  --size "$VM_SIZE"
  --security-type "TrustedLaunch"
  --enable-secure-boot true
  --enable-vtpm true
  --specialized
  --generate-ssh-keys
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

az vm create "${CREATE_ARGS[@]}" --query "{name:name, privateIp:privateIpAddress, publicIp:publicIpAddress, state:powerState}" -o table

# 7. Clean up temporary staging resources
echo "==> [7/7] Cleaning up temporary snapshot and storage account ..."
az snapshot delete -g "$VM_RG" -n "$SNAP_NAME" -o none
az storage account delete -g "$VM_RG" -n "$SA_NAME" --yes -o none

echo ""
echo "DONE! $NEW_VM is running with Trusted Launch + Secure Boot + ESET UEFI signature."
echo "Reminder: SSH in to verify 'mokutil --sb-state', 'sudo systemctl status efs', and update hostname if needed."
locals {
  validated = jsondecode(file("${path.module}/pre_validated_groups.json"))
  groups    = local.validated.groups
}

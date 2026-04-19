output "group_ids" {
  description = "Object IDs of created groups keyed by group_name"
  value = {
    for k, v in azuread_group.groups :
    k => v.object_id
  }
}

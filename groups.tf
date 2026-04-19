locals {
  groups_map = {
    for g in local.groups :
    g.group_name => g
  }

  # Flatten group → member_object_ids into a map for azuread_group_member
  group_members = {
    for gm in flatten([
      for g in local.groups : [
        for m in g.member_object_ids : {
          key        = "${g.group_name}|${m}"
          group_name = g.group_name
          member_id  = m
        }
      ]
    ]) : gm.key => gm
  }
}

resource "azuread_group" "groups" {
  for_each = local.groups_map

  display_name       = each.value.group_name
  description        = each.value.description
  mail_nickname      = each.value.mail_nickname
  security_enabled   = true
  mail_enabled       = false
  assignable_to_role = each.value.assignable_to_role

  # AzureAD v3.x: owners assigned directly on the group
  owners = each.value.owner_object_ids
}

resource "azuread_group_member" "members" {
  for_each = local.group_members

  group_object_id  = azuread_group.groups[each.value.group_name].object_id
  member_object_id = each.value.member_id
}

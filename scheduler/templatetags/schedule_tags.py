from django import template

register = template.Library()


@register.filter
def get_item(mapping, key):
    if mapping is None:
        return None
    return mapping.get(key)


@register.filter
def get_nested(mapping, key):
    if mapping is None:
        return {}
    return mapping.get(key, {})

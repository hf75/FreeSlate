"""The recipes: what makes a layout, by the key it is found with."""
RECIPES = {}


def recipe(*keys):
    """Marks a function as the recipe of a layout. For several layouts it is given the key too."""
    def keep(make):
        for key in keys:
            if key in RECIPES:
                raise ValueError("two recipes for " + key)
            RECIPES[key] = make if len(keys) == 1 else lambda s, key=key: make(s, key)
        return make
    return keep

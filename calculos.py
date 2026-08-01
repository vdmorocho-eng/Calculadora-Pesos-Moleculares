from molmass import Formula


def calcular_formula(formula: str) -> dict:
    """
    Calcula la masa molar, número de elementos, cantidad total de átomos
    y composición elemental de una fórmula química.
    """

    formula = formula.strip()

    if not formula:
        return {
            "valido": False,
            "error": "Debes ingresar una fórmula química."
        }

    try:
        compuesto = Formula(formula)
        composicion_molmass = compuesto.composition()

        composicion = []
        total_atomos = 0

        # composition() se comporta como una colección indexada por símbolo.
        for simbolo in composicion_molmass:
            elemento = composicion_molmass[simbolo]

            cantidad = elemento.count
            masa_total = elemento.mass
            porcentaje = elemento.fraction * 100

            total_atomos += cantidad

            composicion.append(
                {
                    "Elemento": simbolo,
                    "Cantidad": cantidad,
                    "Masa aportada (g/mol)": round(masa_total, 4),
                    "Porcentaje (%)": round(porcentaje, 2),
                }
            )

        return {
            "valido": True,
            "formula": formula,
            "masa": round(compuesto.mass, 4),
            "atomos": total_atomos,
            "elementos": len(composicion),
            "composicion": composicion,
        }

    except Exception as error:
        return {
            "valido": False,
            "error": f"La fórmula ingresada no es válida: {error}"
        }

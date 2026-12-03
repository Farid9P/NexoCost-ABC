"""Rubros de registro y su relación con las categorías generales del flujo ABC."""
from .conversation import normalized


SECTORS = {
    'Manufactura': (
        'Manufactura', 'Industria alimentaria', 'Elaboración de bebidas', 'Industria textil',
        'Confecciones', 'Industria del cuero y del calzado', 'Industria metalúrgica',
        'Industria metalmecánica', 'Industria química', 'Industria farmacéutica',
        'Industria automotriz', 'Industria del plástico y caucho', 'Industria del papel',
        'Industria de la madera y muebles', 'Impresión y edición', 'Industria electrónica',
        'Fabricación de maquinaria', 'Cerámica, vidrio y cemento',
    ),
    'Comercio': (
        'Comercio mayorista', 'Comercio minorista', 'Comercio electrónico',
        'Distribución comercial', 'Venta y reparación de vehículos',
    ),
    'Servicios': (
        'Servicios', 'Transporte terrestre', 'Transporte aéreo y marítimo',
        'Logística y almacenamiento', 'Educación', 'Salud', 'Tecnología y software',
        'Restaurantes y catering', 'Hotelería', 'Turismo', 'Telecomunicaciones',
        'Servicios financieros y seguros', 'Servicios profesionales',
        'Servicios de mantenimiento', 'Servicios inmobiliarios', 'Servicios administrativos',
        'Actividades artísticas y recreativas', 'Gestión de agua y residuos',
    ),
    'Por precisar': (
        'Construcción', 'Minería', 'Petróleo y gas', 'Agricultura', 'Ganadería',
        'Silvicultura', 'Pesca y acuicultura', 'Energía', 'Otros rubros empresariales',
    ),
}


def suggestions(query=''):
    terms = normalized(query).split()
    matches = []
    for category, labels in SECTORS.items():
        for label in labels:
            text = normalized(label)
            if all(term in text or term in normalized(category) for term in terms):
                matches.append(label)
    if terms:
        matches.sort(key=lambda label: not normalized(label).startswith(' '.join(terms)))
    return matches


def general_sector(value):
    text = normalized(value)
    if any(token in text for token in ('construccion','obra civil','edificacion')):
        return 'Construcción'
    for category, labels in SECTORS.items():
        if text in {normalized(label) for label in labels}:
            return category
    if any(token in text for token in ('manufactur','industrial','industria','fabric')):
        return 'Manufactura'
    if any(term in text.split() for term in ('transporte','transportes','logistica','flete','fletes')):
        return 'Servicios'
    if any(token in text for token in ('comerc','distribuc','venta')):
        return 'Comercio'
    if any(word in text for word in ('servicio','restaurante','catering','hoteleria','diseno','consultor')):
        return 'Servicios'
    return 'Por precisar'

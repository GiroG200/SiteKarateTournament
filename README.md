# Sistema Registro Karate - Daruma

Sistema web para gestión de torneos, competidores, categorías, llaves, resultados, vista en vivo y diplomas.

## Cambios principales incluidos

- Registro de usuarios con roles.
- Administración de torneos.
- Solicitud y aprobación de torneos.
- Carga manual y masiva de competidores.
- Administración de categorías Kata/Kumite.
- Configuración de modalidades por torneo:
  - Kata
  - Kumite
  - Categorías adicionales
- El formulario de competidor respeta la configuración del torneo:
  - Si Kata no está activa, no permite seleccionar Kata.
  - Si Kumite no está activa, no permite seleccionar Kumite.
  - Si Categorías adicionales no está activa, el botón “Más categorías” queda deshabilitado.
- Botones con iconos, tooltips y animaciones suaves.
- Formulario de competidor ordenado.

## Ejecución

```bash
python -m venv venv
venv\Scripts\activate
pip install -r requirements.txt
python app.py
```

Abrir:

```text
http://127.0.0.1:5000
```

## Notas

- Mantén tu archivo `.env` fuera de repositorios públicos.
- Si cambias estructura de base en pruebas, respalda o elimina la base local y vuelve a ejecutar la app.

## Notas históricas consolidadas

### README.md

# Sistema Registro Karate

## Descripción
Sistema web para la gestión de torneos, competidores, dojos y categorías de karate.

## Últimas mejoras
- Tipo de categoría (Oficial / No Oficial)
- Edad desde / hasta obligatoria
- Paginación en categorías (10 registros)
- Botones uniformes y compactos

## Tecnologías
- Flask
- SQLite
- Bootstrap

## Cambios aplicados
## README.md

# Registro Karate - Sistema de Gestión de Competencias

Sistema web para administrar torneos de karate, competidores, categorías, llaves, resultados, vista en vivo y diplomas.

## Funcionalidades principales

- Registro e inicio de sesión de usuarios.
- Roles de usuario: administrador y usuario básico.
- Solicitud de torneos por usuarios básicos.
- Aprobación o rechazo de solicitudes de torneo por administrador.
- Vista de torneos disponibles en el home del usuario básico.
- Carga manual y masiva de competidores.
- Validaciones de categorías Kata/Kumite.
- Generación y vista previa de llaves.
- Resultados, vista en vivo y diplomas.

## Flujo recomendado

1. El usuario básico se registra.
2. El usuario básico solicita un torneo.
3. El administrador aprueba o rechaza la solicitud.
4. Si el torneo es aprobado, el usuario básico puede verlo desde su home.
5. El usuario carga competidores al torneo.
6. Se generan llaves, resultados y diplomas.

## Instalación

```bash
python -m venv venv
venv\Scripts\activate
pip install -r requirements.txt
python app.py
```

Abrir:

```text
http://127.0.0.1:5000
```

## Configuración

Usa `.env` para SMTP y credenciales. No subas `.env` a repositorios públicos.

## Notas

Si necesitas partir limpio durante pruebas, respalda o elimina la base de datos local y vuelve a ejecutar `python app.py`.

## Notas históricas consolidadas

### karate_registro_web/README.md

# Registro Karate Web

Sistema web para administrar competidores, torneos, categorías de competencia, usuarios y notificaciones por correo para eventos de karate.

## Qué hace

- Inicio de sesión y registro de usuarios.
- Roles `admin` y `basico`.
- Gestión de competidores.
- Importación masiva de competidores por Excel/CSV.
- Gestión de torneos y asignación de competidores.
- Catálogo de categorías de Kata y Kumite.
- Dashboard global y por torneo, separado en competidores únicos e inscripciones totales.
- Estadísticas por torneo.
- Exportación de llaves por torneo en ZIP.
- Control de notificaciones previas al torneo.
- Envío de correo de prueba al sensei responsable.
- Exportación a Excel.
- Descarga de errores de importación en Excel.

## Estructura del proyecto

```text
karate_registro_web/
├── app.py
├── requirements.txt
├── .env
├── .env.example
├── README.md
├── plantilla_competidores_karate.xlsx
├── static/
│   └── styles.css
├── templates/
│   ├── base.html
│   ├── home.html
│   ├── login.html
│   ├── registro.html
│   ├── index.html
│   ├── form.html
│   ├── upload.html
│   ├── categorias.html
│   ├── dashboard.html
│   ├── torneos.html
│   ├── torneo_form.html
│   ├── torneo_detalle.html
│   ├── estadisticas.html
│   ├── notificaciones_torneos.html
│   ├── usuarios.html
│   └── import_result.html
└── karate_app/
    ├── __init__.py
    ├── config.py
    ├── constants.py
    ├── db.py
    ├── auth.py
    ├── services.py
    └── routes.py
```

## Explicación de módulos

### `app.py`
Punto de entrada. Solo crea la app y la ejecuta.

### `karate_app/config.py`
Centraliza rutas base, carpeta de cargas, base de datos y variables generales.

### `karate_app/constants.py`
Contiene catálogos por defecto, como la lista inicial de categorías de Kumite.

### `karate_app/db.py`
Administra la conexión SQLite, el cierre de conexión y la creación/migración del esquema.

### `karate_app/auth.py`
Contiene decoradores de autenticación/autorización y hooks de sesión para Flask.

### `karate_app/services.py`
Agrupa la lógica de negocio:
- limpieza y normalización de datos
- validaciones
- importaciones
- exportaciones a Excel
- correos
- gestión de categorías
- asignación de competidores a torneos
- generación de llaves/brackets en Excel
- métricas globales y por torneo

### `karate_app/routes.py`
Define las vistas HTTP y registra todos los endpoints del sistema.

## Requisitos

- Python 3.9 o superior
- pip
- Entorno virtual recomendado

## Instalación

### 1. Crear y activar entorno virtual

En Windows PowerShell:

```powershell
python -m venv venv
.\venv\Scripts\Activate.ps1
```

### 2. Instalar dependencias

```bash
pip install -r requirements.txt
```

### 3. Configurar variables en `.env`

Copia `.env.example` a `.env` si todavía no existe.

Ejemplo:

```env
SMTP_HOST=smtp.gmail.com
SMTP_PORT=587
SMTP_FROM=tu_correo@gmail.com
SMTP_USER=tu_correo@gmail.com
SMTP_PASSWORD=tu_app_password
SMTP_USE_TLS=1
SECRET_KEY=cambia-esta-clave-si-lo-usas-en-produccion
```

## Cómo ejecutar

```bash
python app.py
```

Luego abre:

```text
http://127.0.0.1:5000
```

## Usuario administrador inicial

Si la base de datos está vacía, se crea automáticamente este usuario:

- Usuario: `admin`
- Contraseña: `admin123`

Cámbiala después de tus primeras pruebas si vas a usar el sistema de forma real.

## Roles de usuario

### Admin
Puede acceder a:
- competidores
- torneos
- categorías
- estadísticas
- control de torneos
- usuarios
- exportaciones
- notificaciones por correo

### Básico
Puede acceder a:
- cargar competidores
- editar competidores
- importar competidores

## Formato esperado para carga de competidores

Columnas esperadas en Excel/CSV:

- `Nombre`
- `Edad`
- `Peso`
- `Sexo`
- `Categoria Kata`
- `Categoria Kumite`
- `Kata`
- `Kumite`
- `Dojo`

También se acepta `Nombre ` con espacio al final, porque el importador lo corrige.

## Normalizaciones automáticas

Durante formularios e importación, el sistema corrige automáticamente varios textos, por ejemplo:

- `Masc`, `Mas`, `mas mas` → `Masculino`
- `Fem` → `Femenino`
- `Sub 14`, `SUB14` → `Sub14`
- `Sub 21`, `SUB21` → `Sub21`


## Llaves por torneo

En el detalle de cada torneo existe el botón **Exportar llaves**.

Qué genera:
- un archivo ZIP
- una carpeta por modalidad (`KATA` y `KUMITE`)
- un Excel por cada categoría con su bracket
- un archivo `resumen_llaves.xlsx` con el detalle de categorías y participantes

La lógica de llaves siembra el bracket completo para evitar cruces del mismo dojo en primera ronda y reducirlos también en segunda ronda cuando la cantidad de participantes lo permite.

## Dashboard

El módulo **Dashboard** entrega:
- métricas globales del sistema
- próximos torneos
- top de dojos
- distribución por sexo y modalidad
- análisis por torneo con top de categorías Kata y Kumite

## Correos SMTP

El sistema usa `.env` para el envío de correos.

### Variables mínimas

- `SMTP_HOST`
- `SMTP_PORT`
- `SMTP_FROM`

### Variables opcionales

- `SMTP_USER`
- `SMTP_PASSWORD`
- `SMTP_USE_TLS`

### Recomendación para Gmail

Usa una **App Password**, no tu contraseña normal.

## Cómo probar el correo

1. Configura `.env`.
2. Ejecuta la app.
3. Crea o edita un torneo con correo del sensei.
4. Entra al detalle del torneo.
5. Presiona **Enviar correo de prueba**.

## Notas de mantenimiento

- La base de datos se llama `competidores.db`.
- La carpeta `uploads/` se crea automáticamente.
- El esquema se actualiza automáticamente si faltan columnas básicas.
- Los errores de importación quedan disponibles para descargar como Excel.

## Recomendaciones para seguir mejorando

- mover `SECRET_KEY` siempre a `.env`
- agregar tests automáticos
- separar rutas en varios módulos si el sistema sigue creciendo
- agregar bitácora de correos enviados
- agregar recuperación de contraseña

## Observación sobre esta refactorización

Se reorganizó el proyecto para que la lógica principal ya no esté concentrada en un único archivo grande. Ahora el código queda separado por responsabilidad:

- configuración
- acceso a datos
- autenticación
- servicios
- rutas

Además, las funciones del backend quedaron documentadas con comentarios y docstrings para facilitar mantenimiento futuro.


## Mejoras en importación

- La carga masiva limpia automáticamente variantes como `Masc`, `Mas`, `Fem`, `Sub 14` y `SUB14`.
- Si una categoría viene muy parecida a una del catálogo, el sistema intenta autocorregirla.
- Si no puede corregirla con suficiente confianza, muestra una sugerencia en la pantalla de errores de importación.

## Nuevas funciones integradas

### Resultados y avance automático
- Cada torneo puede regenerar sus combates desde las llaves actuales.
- Al guardar el ganador de un combate, la llave avanza automáticamente a la ronda siguiente.
- Los BYE se resuelven automáticamente cuando es posible.

### Vista en vivo
- Ruta disponible por torneo para proyectar combates en pantalla.
- Muestra estado, ganadores y se actualiza automáticamente.

### Diplomas
- Exportación de un PDF con diplomas de participación por torneo.
- Requiere la dependencia `reportlab` incluida en `requirements.txt`.

### Ranking
- El dashboard ahora muestra ranking por resultados.
- Puntaje aplicado: Oro 5, Plata 3, Bronce 1.

### Portal externo
- Cada torneo cuenta con una vista pública para compartir participantes y enlace a la vista en vivo.

### karate_registro_web/README_FIX_INITDB.txt

Esta versión usa la base correcta del ZIP DarumaV2 y reemplaza karate_app/__init__.py y karate_app/db.py para corregir el arranque y la creación de tablas.

### karate_registro_web/README_FIX_TORNEO.txt

Fix aplicado: ver_torneo y preview de llaves ya no fallan cuando un torneo aún no tiene categorías válidas para generar llaves.

### karate_registro_web/README_SOLICITAR_TORNEO.txt

Cambios aplicados:
- Usuario básico ve 'Solicitar torneo' en el menú y en el home.
- Limpieza menor del bloque de imports en karate_app/routes.py.
- Base DarumaV3 conservada.

### karate_registro_web/venv/Lib/site-packages/flask/sansio/README.md

# Sansio

This folder contains code that can be used by alternative Flask
implementations, for example Quart. The code therefore cannot do any
IO, nor be part of a likely IO path. Finally this code cannot use the
Flask globals.

### karate_registro_web/venv/Lib/site-packages/numpy/ma/README.rst

==================================
A guide to masked arrays in NumPy
==================================

.. Contents::

See http://www.scipy.org/scipy/numpy/wiki/MaskedArray (dead link)
for updates of this document.


History
-------

As a regular user of MaskedArray, I (Pierre G.F. Gerard-Marchant) became
increasingly frustrated with the subclassing of masked arrays (even if
I can only blame my inexperience). I needed to develop a class of arrays
that could store some additional information along with numerical values,
while keeping the possibility for missing data (picture storing a series
of dates along with measurements, what would later become the `TimeSeries
Scikit <http://projects.scipy.org/scipy/scikits/wiki/TimeSeries>`__
(dead link).

I started to implement such a class, but then quickly realized that
any additional information disappeared when processing these subarrays
(for example, adding a constant value to a subarray would erase its
dates). I ended up writing the equivalent of *numpy.core.ma* for my
particular class, ufuncs included. Everything went fine until I needed to
subclass my new class, when more problems showed up: some attributes of
the new subclass were lost during processing. I identified the culprit as
MaskedArray, which returns masked ndarrays when I expected masked
arrays of my class. I was preparing myself to rewrite *numpy.core.ma*
when I forced myself to learn how to subclass ndarrays. As I became more
familiar with the *__new__* and *__array_finalize__* methods,
I started to wonder why masked arrays were objects, and not ndarrays,
and whether it wouldn't be more convenient for subclassing if they did
behave like regular ndarrays.

The new *maskedarray* is what I eventually come up with. The
main differences with the initial *numpy.core.ma* package are
that MaskedArray is now a subclass of *ndarray* and that the
*_data* section can now be any subclass of *ndarray*. Apart from a
couple of issues listed below, the behavior of the new MaskedArray
class reproduces the old one. Initially the *maskedarray*
implementation was marginally slower than *numpy.ma* in some areas,
but work is underway to speed it up; the expectation is that it can be
made substantially faster than the present *numpy.ma*.


Note that if the subclass has some special methods and
attributes, they are not propagated to the masked version:
this would require a modification of the *__getattribute__*
method (first trying *ndarray.__getattribute__*, then trying
*self._data.__getattribute__* if an exception is raised in the first
place), which really slows things down.

Main differences
----------------

 * The *_data* part of the masked array can be any subclass of ndarray (but not recarray, cf below).
 * *fill_value* is now a property, not a function.
 * in the majority of cases, the mask is forced to *nomask* when no value is actually masked. A notable exception is when a masked array (with no masked values) has just been unpickled.
 * I got rid of the *share_mask* flag, I never understood its purpose.
 * *put*, *putmask* and *take* now mimic the ndarray methods, to avoid unpleasant surprises. Moreover, *put* and *putmask* both update the mask when needed.  * if *a* is a masked array, *bool(a)* raises a *ValueError*, as it does with ndarrays.
 * in the same way, the comparison of two masked arrays is a masked array, not a boolean
 * *filled(a)* returns an array of the same subclass as *a._data*, and no test is performed on whether it is contiguous or not.
 * the mask is always printed, even if it's *nomask*, which makes things easy (for me at least) to remember that a masked array is used.
 * *cumsum* works as if the *_data* array was filled with 0. The mask is preserved, but not updated.
 * *cumprod* works as if the *_data* array was filled with 1. The mask is preserved, but not updated.

New features
------------

This list is non-exhaustive...

 * the *mr_* function mimics *r_* for masked arrays.
 * the *anom* method returns the anomalies (deviations from the average)

Using the new package with numpy.core.ma
----------------------------------------

I tried to make sure that the new package can understand old masked
arrays. Unfortunately, there's no upward compatibility.

For example:

>>> import numpy.core.ma as old_ma
>>> import maskedarray as new_ma
>>> x = old_ma.array([1,2,3,4,5], mask=[0,0,1,0,0])
>>> x
array(data =
 [     1      2 999999      4      5],
      mask =
 [False False True False False],
      fill_value=999999)
>>> y = new_ma.array([1,2,3,4,5], mask=[0,0,1,0,0])
>>> y
array(data = [1 2 -- 4 5],
      mask = [False False True False False],
      fill_value=999999)
>>> x==y
array(data =
 [True True True True True],
      mask =
 [False False True False False],
      fill_value=?)
>>> old_ma.getmask(x) == new_ma.getmask(x)
array([True, True, True, True, True])
>>> old_ma.getmask(y) == new_ma.getmask(y)
array([True, True, False, True, True])
>>> old_ma.getmask(y)
False


Using maskedarray with matplotlib
---------------------------------

Starting with matplotlib 0.91.2, the masked array importing will work with
the maskedarray branch) as well as with earlier versions.

By default matplotlib still uses numpy.ma, but there is an rcParams setting
that you can use to select maskedarray instead.  In the matplotlibrc file
you will find::

  #maskedarray : False       # True to use external maskedarray module
                             # instead of numpy.ma; this is a temporary #
                             setting for testing maskedarray.


Uncomment and set to True to select maskedarray everywhere.
Alternatively, you can test a script with maskedarray by using a
command-line option, e.g.::

  python simple_plot.py --maskedarray


Masked records
--------------

Like *numpy.ma.core*, the *ndarray*-based implementation
of MaskedArray is limited when working with records: you can
mask any record of the array, but not a field in a record. If you
need this feature, you may want to give the *mrecords* package
a try (available in the *maskedarray* directory in the scipy
sandbox). This module defines a new class, *MaskedRecord*. An
instance of this class accepts a *recarray* as data, and uses two
masks: the *fieldmask* has as many entries as records in the array,
each entry with the same fields as a record, but of boolean types:
they indicate whether the field is masked or not; a record entry
is flagged as masked in the *mask* array if all the fields are
masked. A few examples in the file should give you an idea of what
can be done. Note that *mrecords* is still experimental...

Optimizing maskedarray
----------------------

Should masked arrays be filled before processing or not?
--------------------------------------------------------

In the current implementation, most operations on masked arrays involve
the following steps:

 * the input arrays are filled
 * the operation is performed on the filled arrays
 * the mask is set for the results, from the combination of the input masks and the mask corresponding to the domain of the operation.

For example, consider the division of two masked arrays::

  import numpy
  import maskedarray as ma
  x = ma.array([1,2,3,4],mask=[1,0,0,0], dtype=numpy.float64)
  y = ma.array([-1,0,1,2], mask=[0,0,0,1], dtype=numpy.float64)

The division of x by y is then computed as::

  d1 = x.filled(0) # d1 = array([0., 2., 3., 4.])
  d2 = y.filled(1) # array([-1.,  0.,  1.,  1.])
  m = ma.mask_or(ma.getmask(x), ma.getmask(y)) # m =
  array([True,False,False,True])
  dm = ma.divide.domain(d1,d2) # array([False,  True, False, False])
  result = (d1/d2).view(MaskedArray) # masked_array([-0. inf, 3., 4.])
  result._mask = logical_or(m, dm)

Note that a division by zero takes place. To avoid it, we can consider
to fill the input arrays, taking the domain mask into account, so that::

  d1 = x._data.copy() # d1 = array([1., 2., 3., 4.])
  d2 = y._data.copy() # array([-1.,  0.,  1.,  2.])
  dm = ma.divide.domain(d1,d2) # array([False,  True, False, False])
  numpy.putmask(d2, dm, 1) # d2 = array([-1.,  1.,  1.,  2.])
  m = ma.mask_or(ma.getmask(x), ma.getmask(y)) # m =
  array([True,False,False,True])
  result = (d1/d2).view(MaskedArray) # masked_array([-1. 0., 3., 2.])
  result._mask = logical_or(m, dm)

Note that the *.copy()* is required to avoid updating the inputs with
*putmask*.  The *.filled()* method also involves a *.copy()*.

A third possibility consists in avoid filling the arrays::

  d1 = x._data # d1 = array([1., 2., 3., 4.])
  d2 = y._data # array([-1.,  0.,  1.,  2.])
  dm = ma.divide.domain(d1,d2) # array([False,  True, False, False])
  m = ma.mask_or(ma.getmask(x), ma.getmask(y)) # m =
  array([True,False,False,True])
  result = (d1/d2).view(MaskedArray) # masked_array([-1. inf, 3., 2.])
  result._mask = logical_or(m, dm)

Note that here again the division by zero takes place.

A quick benchmark gives the following results:

 * *numpy.ma.divide*  : 2.69 ms per loop
 * classical division     : 2.21 ms per loop
 * division w/ prefilling : 2.34 ms per loop
 * division w/o filling   : 1.55 ms per loop

So, is it worth filling the arrays beforehand ? Yes, if we are interested
in avoiding floating-point exceptions that may fill the result with infs
and nans. No, if we are only interested into speed...


Thanks
------

I'd like to thank Paul Dubois, Travis Oliphant and Sasha for the
original masked array package: without you, I would never have started
that (it might be argued that I shouldn't have anyway, but that's
another story...).  I also wish to extend these thanks to Reggie Dugard
and Eric Firing for their suggestions and numerous improvements.


Revision notes
--------------

  * 08/25/2007 : Creation of this page
  * 01/23/2007 : The package has been moved to the SciPy sandbox, and is regularly updated: please check out your SVN version!

### karate_registro_web/venv/Lib/site-packages/pip/_vendor/README.rst

================
Vendoring Policy
================

* Vendored libraries **MUST** not be modified except as required to
  successfully vendor them.
* Vendored libraries **MUST** be released copies of libraries available on
  PyPI.
* Vendored libraries **MUST** be available under a license that allows
  them to be integrated into ``pip``, which is released under the MIT license.
* Vendored libraries **MUST** be accompanied with LICENSE files.
* The versions of libraries vendored in pip **MUST** be reflected in
  ``pip/_vendor/vendor.txt``.
* Vendored libraries **MUST** function without any build steps such as ``2to3``
  or compilation of C code, practically this limits to single source 2.x/3.x and
  pure Python.
* Any modifications made to libraries **MUST** be noted in
  ``pip/_vendor/README.rst`` and their corresponding patches **MUST** be
  included ``tools/vendoring/patches``.
* Vendored libraries should have corresponding ``vendored()`` entries in
  ``pip/_vendor/__init__.py``.

Rationale
=========

Historically pip has not had any dependencies except for ``setuptools`` itself,
choosing instead to implement any functionality it needed to prevent needing
a dependency. However, starting with pip 1.5, we began to replace code that was
implemented inside of pip with reusable libraries from PyPI. This brought the
typical benefits of reusing libraries instead of reinventing the wheel like
higher quality and more battle tested code, centralization of bug fixes
(particularly security sensitive ones), and better/more features for less work.

However, there are several issues with having dependencies in the traditional
way (via ``install_requires``) for pip. These issues are:

**Fragility**
   When pip depends on another library to function then if for whatever reason
   that library either isn't installed or an incompatible version is installed
   then pip ceases to function. This is of course true for all Python
   applications, however for every application *except* for pip the way you fix
   it is by re-running pip. Obviously, when pip can't run, you can't use pip to
   fix pip, so you're left having to manually resolve dependencies and
   installing them by hand.

**Making other libraries uninstallable**
   One of pip's current dependencies is the ``requests`` library, for which pip
   requires a fairly recent version to run.  If pip depended on ``requests`` in
   the traditional manner, then we'd either have to maintain compatibility with
   every ``requests`` version that has ever existed (and ever will), OR allow
   pip to render certain versions of ``requests`` uninstallable. (The second
   issue, although technically true for any Python application, is magnified by
   pip's ubiquity; pip is installed by default in Python, in ``pyvenv``, and in
   ``virtualenv``.)

**Security**
   This might seem puzzling at first glance, since vendoring has a tendency to
   complicate updating dependencies for security updates, and that holds true
   for pip. However, given the *other* reasons for avoiding dependencies, the
   alternative is for pip to reinvent the wheel itself.  This is what pip did
   historically. It forced pip to re-implement its own HTTPS verification
   routines as a workaround for the Python standard library's lack of SSL
   validation, which resulted in similar bugs in the validation routine in
   ``requests`` and ``urllib3``, except that they had to be discovered and
   fixed independently. Even though we're vendoring, reusing libraries keeps
   pip more secure by relying on the great work of our dependencies, *and*
   allowing for faster, easier security fixes by simply pulling in newer
   versions of dependencies.

**Bootstrapping**
   Currently most popular methods of installing pip rely on pip's
   self-contained nature to install pip itself. These tools work by bundling a
   copy of pip, adding it to ``sys.path``, and then executing that copy of pip.
   This is done instead of implementing a "mini installer" (to reduce
   duplication); pip already knows how to install a Python package, and is far
   more battle-tested than any "mini installer" could ever possibly be.

Many downstream redistributors have policies against this kind of bundling, and
instead opt to patch the software they distribute to debundle it and make it
rely on the global versions of the software that they already have packaged
(which may have its own patches applied to it). We (the pip team) would prefer
it if pip was *not* debundled in this manner due to the above reasons and
instead we would prefer it if pip would be left intact as it is now.

In the longer term, if someone has a *portable* solution to the above problems,
other than the bundling method we currently use, that doesn't add additional
problems that are unreasonable then we would be happy to consider, and possibly
switch to said method. This solution must function correctly across all of the
situation that we expect pip to be used and not mandate some external mechanism
such as OS packages.


Modifications
=============

* ``setuptools`` is completely stripped to only keep ``pkg_resources``.
* ``pkg_resources`` has been modified to import its dependencies from
  ``pip._vendor``, and to use the vendored copy of ``platformdirs``
  rather than ``appdirs``.
* ``packaging`` has been modified to import its dependencies from
  ``pip._vendor``.
* ``CacheControl`` has been modified to import its dependencies from
  ``pip._vendor``.
* ``requests`` has been modified to import its other dependencies from
  ``pip._vendor`` and to *not* load ``simplejson`` (all platforms) and
  ``pyopenssl`` (Windows).
* ``platformdirs`` has been modified to import its submodules from ``pip._vendor.platformdirs``.

Automatic Vendoring
===================

Vendoring is automated via the `vendoring <https://pypi.org/project/vendoring/>`_ tool from the content of
``pip/_vendor/vendor.txt`` and the different patches in
``tools/vendoring/patches``.
Launch it via ``vendoring sync . -v`` (requires ``vendoring>=0.2.2``).
Tool configuration is done via ``pyproject.toml``.

To update the vendored library versions, we have a session defined in ``nox``.
The command to upgrade everything is::

    nox -s vendoring -- --upgrade-all --skip urllib3 --skip setuptools

At the time of writing (April 2025) we do not upgrade ``urllib3`` because the
next version is a major upgrade and will be handled as an independent PR. We also
do not upgrade ``setuptools``, because we only rely on ``pkg_resources``, and
tracking every ``setuptools`` change is unnecessary for our needs.


Managing Local Patches
======================

The ``vendoring`` tool automatically applies our local patches, but updating,
the patches sometimes no longer apply cleanly. In that case, the update will
fail. To resolve this, take the following steps:

1. Revert any incomplete changes in the revendoring branch, to ensure you have
   a clean starting point.
2. Run the revendoring of the library with a problem again: ``nox -s vendoring
   -- --upgrade <library_name>``.
3. This will fail again, but you will have the original source in your working
   directory. Review the existing patch against the source, and modify the patch
   to reflect the new version of the source. If you ``git add`` the changes the
   vendoring made, you can modify the source to reflect the patch file and then
   generate a new patch with ``git diff``.
4. Now, revert everything *except* the patch file changes. Leave the modified
   patch file unstaged but saved in the working tree.
5. Re-run the vendoring. This time, it should pick up the changed patch file
   and apply it cleanly. The patch file changes will be committed along with the
   revendoring, so the new commit should be ready to test and publish as a PR.


Debundling
==========

As mentioned in the rationale, we, the pip team, would prefer it if pip was not
debundled (other than optionally ``pip/_vendor/requests/cacert.pem``) and that
pip was left intact. However, if you insist on doing so, we have a
semi-supported method (that we don't test in our CI) and requires a bit of
extra work on your end in order to solve the problems described above.

1. Delete everything in ``pip/_vendor/`` **except** for
   ``pip/_vendor/__init__.py`` and ``pip/_vendor/vendor.txt``.
2. Generate wheels for each of pip's dependencies (and any of their
   dependencies) using your patched copies of these libraries. These must be
   placed somewhere on the filesystem that pip can access (``pip/_vendor`` is
   the default assumption).
3. Modify ``pip/_vendor/__init__.py`` so that the ``DEBUNDLED`` variable is
   ``True``.
4. Upon installation, the ``INSTALLER`` file in pip's own ``dist-info``
   directory should be set to something other than ``pip``, so that pip
   can detect that it wasn't installed using itself.
5. *(optional)* If you've placed the wheels in a location other than
   ``pip/_vendor/``, then modify ``pip/_vendor/__init__.py`` so that the
   ``WHEEL_DIR`` variable points to the location you've placed them.
6. *(optional)* Update the ``pip_self_version_check`` logic to use the
   appropriate logic for determining the latest available version of pip and
   prompt the user with the correct upgrade message.

Note that partial debundling is **NOT** supported. You need to prepare wheels
for all dependencies for successful debundling.

---

## README_CAMBIO_HOME_TORNEOS.md

# Archivos corregidos

Reemplaza estos archivos en tu proyecto:

- `karate_app/routes.py`
- `templates/home.html`

## Cambio aplicado

En `routes.py`, dentro de `home()`, la consulta de `torneos_disponibles_basico` ahora trae todos los torneos de la tabla `torneos`, sin filtrar por usuario creador ni solicitud.

Esto permite que el usuario básico vea todos los torneos disponibles en el home.

## Resultado esperado

Al iniciar sesión como usuario básico, en el home debe aparecer la sección:

**Torneos disponibles para cargar competidores**

con todos los torneos registrados.

---

## README_FIX_HOME_TORNEOS.md

# Fix home usuario básico

Se reemplazó la función `home()` para pasar correctamente `torneos_disponibles_basico` al template.

La consulta ahora muestra torneos que:
- provienen de una solicitud aprobada y vinculada con `torneo_id`; o
- tienen `creado_por_usuario_id` igual al usuario básico conectado.

También se mantiene el bloque visual en `templates/home.html`.

---

## README_FIX_TORNEOS_HOME.txt

Fix aplicado:
- El home del usuario básico ahora lista torneos aprobados vinculados por torneo_solicitudes.torneo_id.
- Se agregó helper para aprobar solicitud garantizando que se cree el torneo y se guarde torneo_id.
- Se corrigió conteo de categorías para no contar claves del diccionario.

---

## README.md

# Sansio

This folder contains code that can be used by alternative Flask
implementations, for example Quart. The code therefore cannot do any
IO, nor be part of a likely IO path. Finally this code cannot use the
Flask globals.

---

## README.rst

==================================
A guide to masked arrays in NumPy
==================================

.. Contents::

See http://www.scipy.org/scipy/numpy/wiki/MaskedArray (dead link)
for updates of this document.


History
-------

As a regular user of MaskedArray, I (Pierre G.F. Gerard-Marchant) became
increasingly frustrated with the subclassing of masked arrays (even if
I can only blame my inexperience). I needed to develop a class of arrays
that could store some additional information along with numerical values,
while keeping the possibility for missing data (picture storing a series
of dates along with measurements, what would later become the `TimeSeries
Scikit <http://projects.scipy.org/scipy/scikits/wiki/TimeSeries>`__
(dead link).

I started to implement such a class, but then quickly realized that
any additional information disappeared when processing these subarrays
(for example, adding a constant value to a subarray would erase its
dates). I ended up writing the equivalent of *numpy.core.ma* for my
particular class, ufuncs included. Everything went fine until I needed to
subclass my new class, when more problems showed up: some attributes of
the new subclass were lost during processing. I identified the culprit as
MaskedArray, which returns masked ndarrays when I expected masked
arrays of my class. I was preparing myself to rewrite *numpy.core.ma*
when I forced myself to learn how to subclass ndarrays. As I became more
familiar with the *__new__* and *__array_finalize__* methods,
I started to wonder why masked arrays were objects, and not ndarrays,
and whether it wouldn't be more convenient for subclassing if they did
behave like regular ndarrays.

The new *maskedarray* is what I eventually come up with. The
main differences with the initial *numpy.core.ma* package are
that MaskedArray is now a subclass of *ndarray* and that the
*_data* section can now be any subclass of *ndarray*. Apart from a
couple of issues listed below, the behavior of the new MaskedArray
class reproduces the old one. Initially the *maskedarray*
implementation was marginally slower than *numpy.ma* in some areas,
but work is underway to speed it up; the expectation is that it can be
made substantially faster than the present *numpy.ma*.


Note that if the subclass has some special methods and
attributes, they are not propagated to the masked version:
this would require a modification of the *__getattribute__*
method (first trying *ndarray.__getattribute__*, then trying
*self._data.__getattribute__* if an exception is raised in the first
place), which really slows things down.

Main differences
----------------

 * The *_data* part of the masked array can be any subclass of ndarray (but not recarray, cf below).
 * *fill_value* is now a property, not a function.
 * in the majority of cases, the mask is forced to *nomask* when no value is actually masked. A notable exception is when a masked array (with no masked values) has just been unpickled.
 * I got rid of the *share_mask* flag, I never understood its purpose.
 * *put*, *putmask* and *take* now mimic the ndarray methods, to avoid unpleasant surprises. Moreover, *put* and *putmask* both update the mask when needed.  * if *a* is a masked array, *bool(a)* raises a *ValueError*, as it does with ndarrays.
 * in the same way, the comparison of two masked arrays is a masked array, not a boolean
 * *filled(a)* returns an array of the same subclass as *a._data*, and no test is performed on whether it is contiguous or not.
 * the mask is always printed, even if it's *nomask*, which makes things easy (for me at least) to remember that a masked array is used.
 * *cumsum* works as if the *_data* array was filled with 0. The mask is preserved, but not updated.
 * *cumprod* works as if the *_data* array was filled with 1. The mask is preserved, but not updated.

New features
------------

This list is non-exhaustive...

 * the *mr_* function mimics *r_* for masked arrays.
 * the *anom* method returns the anomalies (deviations from the average)

Using the new package with numpy.core.ma
----------------------------------------

I tried to make sure that the new package can understand old masked
arrays. Unfortunately, there's no upward compatibility.

For example:

>>> import numpy.core.ma as old_ma
>>> import maskedarray as new_ma
>>> x = old_ma.array([1,2,3,4,5], mask=[0,0,1,0,0])
>>> x
array(data =
 [     1      2 999999      4      5],
      mask =
 [False False True False False],
      fill_value=999999)
>>> y = new_ma.array([1,2,3,4,5], mask=[0,0,1,0,0])
>>> y
array(data = [1 2 -- 4 5],
      mask = [False False True False False],
      fill_value=999999)
>>> x==y
array(data =
 [True True True True True],
      mask =
 [False False True False False],
      fill_value=?)
>>> old_ma.getmask(x) == new_ma.getmask(x)
array([True, True, True, True, True])
>>> old_ma.getmask(y) == new_ma.getmask(y)
array([True, True, False, True, True])
>>> old_ma.getmask(y)
False


Using maskedarray with matplotlib
---------------------------------

Starting with matplotlib 0.91.2, the masked array importing will work with
the maskedarray branch) as well as with earlier versions.

By default matplotlib still uses numpy.ma, but there is an rcParams setting
that you can use to select maskedarray instead.  In the matplotlibrc file
you will find::

  #maskedarray : False       # True to use external maskedarray module
                             # instead of numpy.ma; this is a temporary #
                             setting for testing maskedarray.


Uncomment and set to True to select maskedarray everywhere.
Alternatively, you can test a script with maskedarray by using a
command-line option, e.g.::

  python simple_plot.py --maskedarray


Masked records
--------------

Like *numpy.ma.core*, the *ndarray*-based implementation
of MaskedArray is limited when working with records: you can
mask any record of the array, but not a field in a record. If you
need this feature, you may want to give the *mrecords* package
a try (available in the *maskedarray* directory in the scipy
sandbox). This module defines a new class, *MaskedRecord*. An
instance of this class accepts a *recarray* as data, and uses two
masks: the *fieldmask* has as many entries as records in the array,
each entry with the same fields as a record, but of boolean types:
they indicate whether the field is masked or not; a record entry
is flagged as masked in the *mask* array if all the fields are
masked. A few examples in the file should give you an idea of what
can be done. Note that *mrecords* is still experimental...

Optimizing maskedarray
----------------------

Should masked arrays be filled before processing or not?
--------------------------------------------------------

In the current implementation, most operations on masked arrays involve
the following steps:

 * the input arrays are filled
 * the operation is performed on the filled arrays
 * the mask is set for the results, from the combination of the input masks and the mask corresponding to the domain of the operation.

For example, consider the division of two masked arrays::

  import numpy
  import maskedarray as ma
  x = ma.array([1,2,3,4],mask=[1,0,0,0], dtype=numpy.float64)
  y = ma.array([-1,0,1,2], mask=[0,0,0,1], dtype=numpy.float64)

The division of x by y is then computed as::

  d1 = x.filled(0) # d1 = array([0., 2., 3., 4.])
  d2 = y.filled(1) # array([-1.,  0.,  1.,  1.])
  m = ma.mask_or(ma.getmask(x), ma.getmask(y)) # m =
  array([True,False,False,True])
  dm = ma.divide.domain(d1,d2) # array([False,  True, False, False])
  result = (d1/d2).view(MaskedArray) # masked_array([-0. inf, 3., 4.])
  result._mask = logical_or(m, dm)

Note that a division by zero takes place. To avoid it, we can consider
to fill the input arrays, taking the domain mask into account, so that::

  d1 = x._data.copy() # d1 = array([1., 2., 3., 4.])
  d2 = y._data.copy() # array([-1.,  0.,  1.,  2.])
  dm = ma.divide.domain(d1,d2) # array([False,  True, False, False])
  numpy.putmask(d2, dm, 1) # d2 = array([-1.,  1.,  1.,  2.])
  m = ma.mask_or(ma.getmask(x), ma.getmask(y)) # m =
  array([True,False,False,True])
  result = (d1/d2).view(MaskedArray) # masked_array([-1. 0., 3., 2.])
  result._mask = logical_or(m, dm)

Note that the *.copy()* is required to avoid updating the inputs with
*putmask*.  The *.filled()* method also involves a *.copy()*.

A third possibility consists in avoid filling the arrays::

  d1 = x._data # d1 = array([1., 2., 3., 4.])
  d2 = y._data # array([-1.,  0.,  1.,  2.])
  dm = ma.divide.domain(d1,d2) # array([False,  True, False, False])
  m = ma.mask_or(ma.getmask(x), ma.getmask(y)) # m =
  array([True,False,False,True])
  result = (d1/d2).view(MaskedArray) # masked_array([-1. inf, 3., 2.])
  result._mask = logical_or(m, dm)

Note that here again the division by zero takes place.

A quick benchmark gives the following results:

 * *numpy.ma.divide*  : 2.69 ms per loop
 * classical division     : 2.21 ms per loop
 * division w/ prefilling : 2.34 ms per loop
 * division w/o filling   : 1.55 ms per loop

So, is it worth filling the arrays beforehand ? Yes, if we are interested
in avoiding floating-point exceptions that may fill the result with infs
and nans. No, if we are only interested into speed...


Thanks
------

I'd like to thank Paul Dubois, Travis Oliphant and Sasha for the
original masked array package: without you, I would never have started
that (it might be argued that I shouldn't have anyway, but that's
another story...).  I also wish to extend these thanks to Reggie Dugard
and Eric Firing for their suggestions and numerous improvements.


Revision notes
--------------

  * 08/25/2007 : Creation of this page
  * 01/23/2007 : The package has been moved to the SciPy sandbox, and is regularly updated: please check out your SVN version!

---

## umath-validation-set-README.txt

Steps to validate transcendental functions:
1) Add a file 'umath-validation-set-<ufuncname>.txt', where ufuncname is name of
   the function in NumPy you want to validate
2) The file should contain 4 columns: dtype,input,expected output,ulperror
    a. dtype: one of np.float16, np.float32, np.float64
    b. input: floating point input to ufunc in hex. Example: 0x414570a4
       represents 12.340000152587890625
    c. expected output: floating point output for the corresponding input in hex.
       This should be computed using a high(er) precision library and then rounded to
       same format as the input.
    d. ulperror: expected maximum ulp error of the function. This
       should be same across all rows of the same dtype. Otherwise, the function is
       tested for the maximum ulp error among all entries of that dtype.
3) Add file umath-validation-set-<ufuncname>.txt to the test file test_umath_accuracy.py
   which will then validate your ufunc.

---

## README.rst

================
Vendoring Policy
================

* Vendored libraries **MUST** not be modified except as required to
  successfully vendor them.
* Vendored libraries **MUST** be released copies of libraries available on
  PyPI.
* Vendored libraries **MUST** be available under a license that allows
  them to be integrated into ``pip``, which is released under the MIT license.
* Vendored libraries **MUST** be accompanied with LICENSE files.
* The versions of libraries vendored in pip **MUST** be reflected in
  ``pip/_vendor/vendor.txt``.
* Vendored libraries **MUST** function without any build steps such as ``2to3``
  or compilation of C code, practically this limits to single source 2.x/3.x and
  pure Python.
* Any modifications made to libraries **MUST** be noted in
  ``pip/_vendor/README.rst`` and their corresponding patches **MUST** be
  included ``tools/vendoring/patches``.
* Vendored libraries should have corresponding ``vendored()`` entries in
  ``pip/_vendor/__init__.py``.

Rationale
=========

Historically pip has not had any dependencies except for ``setuptools`` itself,
choosing instead to implement any functionality it needed to prevent needing
a dependency. However, starting with pip 1.5, we began to replace code that was
implemented inside of pip with reusable libraries from PyPI. This brought the
typical benefits of reusing libraries instead of reinventing the wheel like
higher quality and more battle tested code, centralization of bug fixes
(particularly security sensitive ones), and better/more features for less work.

However, there are several issues with having dependencies in the traditional
way (via ``install_requires``) for pip. These issues are:

**Fragility**
   When pip depends on another library to function then if for whatever reason
   that library either isn't installed or an incompatible version is installed
   then pip ceases to function. This is of course true for all Python
   applications, however for every application *except* for pip the way you fix
   it is by re-running pip. Obviously, when pip can't run, you can't use pip to
   fix pip, so you're left having to manually resolve dependencies and
   installing them by hand.

**Making other libraries uninstallable**
   One of pip's current dependencies is the ``requests`` library, for which pip
   requires a fairly recent version to run.  If pip depended on ``requests`` in
   the traditional manner, then we'd either have to maintain compatibility with
   every ``requests`` version that has ever existed (and ever will), OR allow
   pip to render certain versions of ``requests`` uninstallable. (The second
   issue, although technically true for any Python application, is magnified by
   pip's ubiquity; pip is installed by default in Python, in ``pyvenv``, and in
   ``virtualenv``.)

**Security**
   This might seem puzzling at first glance, since vendoring has a tendency to
   complicate updating dependencies for security updates, and that holds true
   for pip. However, given the *other* reasons for avoiding dependencies, the
   alternative is for pip to reinvent the wheel itself.  This is what pip did
   historically. It forced pip to re-implement its own HTTPS verification
   routines as a workaround for the Python standard library's lack of SSL
   validation, which resulted in similar bugs in the validation routine in
   ``requests`` and ``urllib3``, except that they had to be discovered and
   fixed independently. Even though we're vendoring, reusing libraries keeps
   pip more secure by relying on the great work of our dependencies, *and*
   allowing for faster, easier security fixes by simply pulling in newer
   versions of dependencies.

**Bootstrapping**
   Currently most popular methods of installing pip rely on pip's
   self-contained nature to install pip itself. These tools work by bundling a
   copy of pip, adding it to ``sys.path``, and then executing that copy of pip.
   This is done instead of implementing a "mini installer" (to reduce
   duplication); pip already knows how to install a Python package, and is far
   more battle-tested than any "mini installer" could ever possibly be.

Many downstream redistributors have policies against this kind of bundling, and
instead opt to patch the software they distribute to debundle it and make it
rely on the global versions of the software that they already have packaged
(which may have its own patches applied to it). We (the pip team) would prefer
it if pip was *not* debundled in this manner due to the above reasons and
instead we would prefer it if pip would be left intact as it is now.

In the longer term, if someone has a *portable* solution to the above problems,
other than the bundling method we currently use, that doesn't add additional
problems that are unreasonable then we would be happy to consider, and possibly
switch to said method. This solution must function correctly across all of the
situation that we expect pip to be used and not mandate some external mechanism
such as OS packages.


Modifications
=============

* ``setuptools`` is completely stripped to only keep ``pkg_resources``.
* ``pkg_resources`` has been modified to import its dependencies from
  ``pip._vendor``, and to use the vendored copy of ``platformdirs``
  rather than ``appdirs``.
* ``packaging`` has been modified to import its dependencies from
  ``pip._vendor``.
* ``CacheControl`` has been modified to import its dependencies from
  ``pip._vendor``.
* ``requests`` has been modified to import its other dependencies from
  ``pip._vendor`` and to *not* load ``simplejson`` (all platforms) and
  ``pyopenssl`` (Windows).
* ``platformdirs`` has been modified to import its submodules from ``pip._vendor.platformdirs``.

Automatic Vendoring
===================

Vendoring is automated via the `vendoring <https://pypi.org/project/vendoring/>`_ tool from the content of
``pip/_vendor/vendor.txt`` and the different patches in
``tools/vendoring/patches``.
Launch it via ``vendoring sync . -v`` (requires ``vendoring>=0.2.2``).
Tool configuration is done via ``pyproject.toml``.

To update the vendored library versions, we have a session defined in ``nox``.
The command to upgrade everything is::

    nox -s vendoring -- --upgrade-all --skip urllib3 --skip setuptools

At the time of writing (April 2025) we do not upgrade ``urllib3`` because the
next version is a major upgrade and will be handled as an independent PR. We also
do not upgrade ``setuptools``, because we only rely on ``pkg_resources``, and
tracking every ``setuptools`` change is unnecessary for our needs.


Managing Local Patches
======================

The ``vendoring`` tool automatically applies our local patches, but updating,
the patches sometimes no longer apply cleanly. In that case, the update will
fail. To resolve this, take the following steps:

1. Revert any incomplete changes in the revendoring branch, to ensure you have
   a clean starting point.
2. Run the revendoring of the library with a problem again: ``nox -s vendoring
   -- --upgrade <library_name>``.
3. This will fail again, but you will have the original source in your working
   directory. Review the existing patch against the source, and modify the patch
   to reflect the new version of the source. If you ``git add`` the changes the
   vendoring made, you can modify the source to reflect the patch file and then
   generate a new patch with ``git diff``.
4. Now, revert everything *except* the patch file changes. Leave the modified
   patch file unstaged but saved in the working tree.
5. Re-run the vendoring. This time, it should pick up the changed patch file
   and apply it cleanly. The patch file changes will be committed along with the
   revendoring, so the new commit should be ready to test and publish as a PR.


Debundling
==========

As mentioned in the rationale, we, the pip team, would prefer it if pip was not
debundled (other than optionally ``pip/_vendor/requests/cacert.pem``) and that
pip was left intact. However, if you insist on doing so, we have a
semi-supported method (that we don't test in our CI) and requires a bit of
extra work on your end in order to solve the problems described above.

1. Delete everything in ``pip/_vendor/`` **except** for
   ``pip/_vendor/__init__.py`` and ``pip/_vendor/vendor.txt``.
2. Generate wheels for each of pip's dependencies (and any of their
   dependencies) using your patched copies of these libraries. These must be
   placed somewhere on the filesystem that pip can access (``pip/_vendor`` is
   the default assumption).
3. Modify ``pip/_vendor/__init__.py`` so that the ``DEBUNDLED`` variable is
   ``True``.
4. Upon installation, the ``INSTALLER`` file in pip's own ``dist-info``
   directory should be set to something other than ``pip``, so that pip
   can detect that it wasn't installed using itself.
5. *(optional)* If you've placed the wheels in a location other than
   ``pip/_vendor/``, then modify ``pip/_vendor/__init__.py`` so that the
   ``WHEEL_DIR`` variable points to the location you've placed them.
6. *(optional)* Update the ``pip_self_version_check`` logic to use the
   appropriate logic for determining the latest available version of pip and
   prompt the user with the correct upgrade message.

Note that partial debundling is **NOT** supported. You need to prepare wheels
for all dependencies for successful debundling.

---

## 00readme.txt

This directory is a convenient place to put
fonts where Reportlab will find them. If running
in a server environment, this is a good place to
put Type 1 fonts needed by your application. If
in a desktop environment, you might prefer to add
your font directories to the T1SearchPath in
reportlab/rl_config.py instead.

---

## DarkGarden-readme.txt

Dark Garden
===========



GENERAL

Dark Garden is a decorative outline font of unusual shape. The typeface
is based on author's original hand drawings. The letterform is complex,
with all characters decorated with spikes resembling thorns or flames,
character spacing is very dense. Such a theme makes it a great font for
titles, banners, logos etc.

As of version 1.1, Dark Garden includes letters of the English alphabet,
Polish and German diacritic characters and some punctuation. Unicode
encoding is used. The font is equipped with hinting information to allow
high quality rendering at small point sizes. Only horizontal and
vertical hints are currently used, future versions might take advantage
of truetype hinting instructions some day. There are also a lot of
kerning pairs defined in the font - they were chosen after looking at a
choice of Polish and English texts and selecting the character pairs
that needed manual kerning.

The font was created with PfaEdit / FontForge
(http://fontforge.sourceforge.net/) - an opensource font editing tool.
Pfaedit uses its own text-based file format which can then be exported
to truetype, postscript, opentype and many other font formats. This
makes it possible to generate font files for Dark Garden in any of the
many supported formats, so it can be used on almost any platform. So
far, the truetype version has been tested on X11 (Linux) and Windows,
the opentype version worked on Windows but not X11. Truetype should also
work on Mac OS.



INSTALLATION

Installation is described for the truetype version of the font (which is
what most users will need).

On Windows:
* Extract .ttf files from the archive into a temporary directory
* In the Control Panel choose Fonts
* From the File menu choose Install New Font
* Browse to the temporary directory you chose
* "Dark Garden" should appear in the font list - click OK (this may
  require Administrator privileges)

On Linux / UNIX (using KDE):
* Extract .ttf files from the archive into a temporary directory
* In the Control Center choose Font Installer in the System
  Administration tree
* Click on "Administrator Mode" and enter root's password
* Click on "Add Fonts" icon
* Select the .ttf file extracted from the archive and click OK

On Linux / UNIX (using commandline)
  unzip darkgarden-*.ttf.zip
  su
  ginstall -o root -m 644 DarkGardenMK.ttf /usr/X11R6/lib/fonts/TTF
  fc-cache -f



COPYRIGHT AND LICENSE

Copyright (C) 1999, 2000, 2004 Michal Kosmulski 
<mkosmul@users.sourceforge.net>

This font is free software; you can redistribute it and/or modify
it under the terms of the GNU General Public License as published by
the Free Software Foundation; either version 2 of the License, or
(at your option) any later version.

This font is distributed in the hope that it will be useful,
but WITHOUT ANY WARRANTY; without even the implied warranty of
MERCHANTABILITY or FITNESS FOR A PARTICULAR PURPOSE.  See the
GNU General Public License for more details.

You should have received a copy of the GNU General Public License
along with this font; if not, write to the Free Software
Foundation, Inc., 675 Mass Ave, Cambridge, MA 02139, USA.

As a special exception, if you create a document which uses
this font, and embed this font or unaltered portions of this font into
the document, this font does not by itself cause the resulting
document to be covered by the GNU General Public License.  This
exception does not however invalidate any other reasons why the
document might be covered by the GNU General Public License.  If you
modify this font, you may extend this exception to your version of the
font, but you are not obligated to do so. If you do not wish to do so,
delete this exception statement from your version.

The text of this license can be found in file COPYING.txt in the
distribution archives. The GNU General Public License text can be found
in file COPYING-GPL.txt.



CONTACTING THE AUTHOR

Send e-mail with questions, bug reports and patches to Michal Kosmulski,
mkosmul@users.sourceforge.net

The homepage of Dark Garden Font is located at
http://darkgarden.sourceforge.net/.

## Ajustes módulo de categorías

- Se agregaron los campos:
  - Tipo de categoría: Oficial / No Oficial
  - Edad desde
  - Edad hasta
- Edad desde y edad hasta son obligatorias.
- La administración de categorías muestra 10 registros por página en Kata y Kumite.
- Se agregaron botones Retroceder / Avanzar.
- Los botones de acción se normalizaron a tamaño pequeño y uniforme.

## Botones con iconos

- Se reemplazaron acciones de texto por iconos sobrios.
- Se agregaron tooltips para Editar, Ver, Eliminar y Agregar.
- Se aplicaron colores por acción y animaciones suaves al pasar el cursor.


## Ajuste formulario de competidor

- El formulario de creación/edición de competidor fue reorganizado en el orden solicitado:
  1. Nombre, Fecha de Nacimiento, Edad
  2. RUT, Peso, Sexo
  3. Kata, Categoría Kata
  4. Kumite, Categoría Kumite
  5. Dojo
- Se agregó soporte de columna `rut` en la tabla `competidores`.

### karate_registro_web/README.md

# Registro Karate - Sistema de Gestión de Competencias

Sistema web para administrar torneos de karate, competidores, categorías, llaves, resultados, vista en vivo y diplomas.

## Funcionalidades principales

- Registro e inicio de sesión de usuarios.
- Roles de usuario: administrador y usuario básico.
- Solicitud de torneos por usuarios básicos.
- Aprobación o rechazo de solicitudes de torneo por administrador.
- Vista de torneos disponibles en el home del usuario básico.
- Carga manual y masiva de competidores.
- Validaciones de categorías Kata/Kumite.
- Generación y vista previa de llaves.
- Resultados, vista en vivo y diplomas.

## Flujo recomendado

1. El usuario básico se registra.
2. El usuario básico solicita un torneo.
3. El administrador aprueba o rechaza la solicitud.
4. Si el torneo es aprobado, el usuario básico puede verlo desde su home.
5. El usuario carga competidores al torneo.
6. Se generan llaves, resultados y diplomas.

## Instalación

```bash
python -m venv venv
venv\Scripts\activate
pip install -r requirements.txt
python app.py
```

Abrir:

```text
http://127.0.0.1:5000
```

## Configuración

Usa `.env` para SMTP y credenciales. No subas `.env` a repositorios públicos.

## Notas

Si necesitas partir limpio durante pruebas, respalda o elimina la base de datos local y vuelve a ejecutar `python app.py`.

## Notas históricas consolidadas

### karate_registro_web/README.md

# Registro Karate Web

Sistema web para administrar competidores, torneos, categorías de competencia, usuarios y notificaciones por correo para eventos de karate.

## Qué hace

- Inicio de sesión y registro de usuarios.
- Roles `admin` y `basico`.
- Gestión de competidores.
- Importación masiva de competidores por Excel/CSV.
- Gestión de torneos y asignación de competidores.
- Catálogo de categorías de Kata y Kumite.
- Dashboard global y por torneo, separado en competidores únicos e inscripciones totales.
- Estadísticas por torneo.
- Exportación de llaves por torneo en ZIP.
- Control de notificaciones previas al torneo.
- Envío de correo de prueba al sensei responsable.
- Exportación a Excel.
- Descarga de errores de importación en Excel.

## Estructura del proyecto

```text
karate_registro_web/
├── app.py
├── requirements.txt
├── .env
├── .env.example
├── README.md
├── plantilla_competidores_karate.xlsx
├── static/
│   └── styles.css
├── templates/
│   ├── base.html
│   ├── home.html
│   ├── login.html
│   ├── registro.html
│   ├── index.html
│   ├── form.html
│   ├── upload.html
│   ├── categorias.html
│   ├── dashboard.html
│   ├── torneos.html
│   ├── torneo_form.html
│   ├── torneo_detalle.html
│   ├── estadisticas.html
│   ├── notificaciones_torneos.html
│   ├── usuarios.html
│   └── import_result.html
└── karate_app/
    ├── __init__.py
    ├── config.py
    ├── constants.py
    ├── db.py
    ├── auth.py
    ├── services.py
    └── routes.py
```

## Explicación de módulos

### `app.py`
Punto de entrada. Solo crea la app y la ejecuta.

### `karate_app/config.py`
Centraliza rutas base, carpeta de cargas, base de datos y variables generales.

### `karate_app/constants.py`
Contiene catálogos por defecto, como la lista inicial de categorías de Kumite.

### `karate_app/db.py`
Administra la conexión SQLite, el cierre de conexión y la creación/migración del esquema.

### `karate_app/auth.py`
Contiene decoradores de autenticación/autorización y hooks de sesión para Flask.

### `karate_app/services.py`
Agrupa la lógica de negocio:
- limpieza y normalización de datos
- validaciones
- importaciones
- exportaciones a Excel
- correos
- gestión de categorías
- asignación de competidores a torneos
- generación de llaves/brackets en Excel
- métricas globales y por torneo

### `karate_app/routes.py`
Define las vistas HTTP y registra todos los endpoints del sistema.

## Requisitos

- Python 3.9 o superior
- pip
- Entorno virtual recomendado

## Instalación

### 1. Crear y activar entorno virtual

En Windows PowerShell:

```powershell
python -m venv venv
.\venv\Scripts\Activate.ps1
```

### 2. Instalar dependencias

```bash
pip install -r requirements.txt
```

### 3. Configurar variables en `.env`

Copia `.env.example` a `.env` si todavía no existe.

Ejemplo:

```env
SMTP_HOST=smtp.gmail.com
SMTP_PORT=587
SMTP_FROM=tu_correo@gmail.com
SMTP_USER=tu_correo@gmail.com
SMTP_PASSWORD=tu_app_password
SMTP_USE_TLS=1
SECRET_KEY=cambia-esta-clave-si-lo-usas-en-produccion
```

## Cómo ejecutar

```bash
python app.py
```

Luego abre:

```text
http://127.0.0.1:5000
```

## Usuario administrador inicial

Si la base de datos está vacía, se crea automáticamente este usuario:

- Usuario: `admin`
- Contraseña: `admin123`

Cámbiala después de tus primeras pruebas si vas a usar el sistema de forma real.

## Roles de usuario

### Admin
Puede acceder a:
- competidores
- torneos
- categorías
- estadísticas
- control de torneos
- usuarios
- exportaciones
- notificaciones por correo

### Básico
Puede acceder a:
- cargar competidores
- editar competidores
- importar competidores

## Formato esperado para carga de competidores

Columnas esperadas en Excel/CSV:

- `Nombre`
- `Edad`
- `Peso`
- `Sexo`
- `Categoria Kata`
- `Categoria Kumite`
- `Kata`
- `Kumite`
- `Dojo`

También se acepta `Nombre ` con espacio al final, porque el importador lo corrige.

## Normalizaciones automáticas

Durante formularios e importación, el sistema corrige automáticamente varios textos, por ejemplo:

- `Masc`, `Mas`, `mas mas` → `Masculino`
- `Fem` → `Femenino`
- `Sub 14`, `SUB14` → `Sub14`
- `Sub 21`, `SUB21` → `Sub21`


## Llaves por torneo

En el detalle de cada torneo existe el botón **Exportar llaves**.

Qué genera:
- un archivo ZIP
- una carpeta por modalidad (`KATA` y `KUMITE`)
- un Excel por cada categoría con su bracket
- un archivo `resumen_llaves.xlsx` con el detalle de categorías y participantes

La lógica de llaves siembra el bracket completo para evitar cruces del mismo dojo en primera ronda y reducirlos también en segunda ronda cuando la cantidad de participantes lo permite.

## Dashboard

El módulo **Dashboard** entrega:
- métricas globales del sistema
- próximos torneos
- top de dojos
- distribución por sexo y modalidad
- análisis por torneo con top de categorías Kata y Kumite

## Correos SMTP

El sistema usa `.env` para el envío de correos.

### Variables mínimas

- `SMTP_HOST`
- `SMTP_PORT`
- `SMTP_FROM`

### Variables opcionales

- `SMTP_USER`
- `SMTP_PASSWORD`
- `SMTP_USE_TLS`

### Recomendación para Gmail

Usa una **App Password**, no tu contraseña normal.

## Cómo probar el correo

1. Configura `.env`.
2. Ejecuta la app.
3. Crea o edita un torneo con correo del sensei.
4. Entra al detalle del torneo.
5. Presiona **Enviar correo de prueba**.

## Notas de mantenimiento

- La base de datos se llama `competidores.db`.
- La carpeta `uploads/` se crea automáticamente.
- El esquema se actualiza automáticamente si faltan columnas básicas.
- Los errores de importación quedan disponibles para descargar como Excel.

## Recomendaciones para seguir mejorando

- mover `SECRET_KEY` siempre a `.env`
- agregar tests automáticos
- separar rutas en varios módulos si el sistema sigue creciendo
- agregar bitácora de correos enviados
- agregar recuperación de contraseña

## Observación sobre esta refactorización

Se reorganizó el proyecto para que la lógica principal ya no esté concentrada en un único archivo grande. Ahora el código queda separado por responsabilidad:

- configuración
- acceso a datos
- autenticación
- servicios
- rutas

Además, las funciones del backend quedaron documentadas con comentarios y docstrings para facilitar mantenimiento futuro.


## Mejoras en importación

- La carga masiva limpia automáticamente variantes como `Masc`, `Mas`, `Fem`, `Sub 14` y `SUB14`.
- Si una categoría viene muy parecida a una del catálogo, el sistema intenta autocorregirla.
- Si no puede corregirla con suficiente confianza, muestra una sugerencia en la pantalla de errores de importación.

## Nuevas funciones integradas

### Resultados y avance automático
- Cada torneo puede regenerar sus combates desde las llaves actuales.
- Al guardar el ganador de un combate, la llave avanza automáticamente a la ronda siguiente.
- Los BYE se resuelven automáticamente cuando es posible.

### Vista en vivo
- Ruta disponible por torneo para proyectar combates en pantalla.
- Muestra estado, ganadores y se actualiza automáticamente.

### Diplomas
- Exportación de un PDF con diplomas de participación por torneo.
- Requiere la dependencia `reportlab` incluida en `requirements.txt`.

### Ranking
- El dashboard ahora muestra ranking por resultados.
- Puntaje aplicado: Oro 5, Plata 3, Bronce 1.

### Portal externo
- Cada torneo cuenta con una vista pública para compartir participantes y enlace a la vista en vivo.

### karate_registro_web/README_FIX_INITDB.txt

Esta versión usa la base correcta del ZIP DarumaV2 y reemplaza karate_app/__init__.py y karate_app/db.py para corregir el arranque y la creación de tablas.

### karate_registro_web/README_FIX_TORNEO.txt

Fix aplicado: ver_torneo y preview de llaves ya no fallan cuando un torneo aún no tiene categorías válidas para generar llaves.

### karate_registro_web/README_SOLICITAR_TORNEO.txt

Cambios aplicados:
- Usuario básico ve 'Solicitar torneo' en el menú y en el home.
- Limpieza menor del bloque de imports en karate_app/routes.py.
- Base DarumaV3 conservada.

### karate_registro_web/venv/Lib/site-packages/flask/sansio/README.md

# Sansio

This folder contains code that can be used by alternative Flask
implementations, for example Quart. The code therefore cannot do any
IO, nor be part of a likely IO path. Finally this code cannot use the
Flask globals.

### karate_registro_web/venv/Lib/site-packages/numpy/ma/README.rst

==================================
A guide to masked arrays in NumPy
==================================

.. Contents::

See http://www.scipy.org/scipy/numpy/wiki/MaskedArray (dead link)
for updates of this document.


History
-------

As a regular user of MaskedArray, I (Pierre G.F. Gerard-Marchant) became
increasingly frustrated with the subclassing of masked arrays (even if
I can only blame my inexperience). I needed to develop a class of arrays
that could store some additional information along with numerical values,
while keeping the possibility for missing data (picture storing a series
of dates along with measurements, what would later become the `TimeSeries
Scikit <http://projects.scipy.org/scipy/scikits/wiki/TimeSeries>`__
(dead link).

I started to implement such a class, but then quickly realized that
any additional information disappeared when processing these subarrays
(for example, adding a constant value to a subarray would erase its
dates). I ended up writing the equivalent of *numpy.core.ma* for my
particular class, ufuncs included. Everything went fine until I needed to
subclass my new class, when more problems showed up: some attributes of
the new subclass were lost during processing. I identified the culprit as
MaskedArray, which returns masked ndarrays when I expected masked
arrays of my class. I was preparing myself to rewrite *numpy.core.ma*
when I forced myself to learn how to subclass ndarrays. As I became more
familiar with the *__new__* and *__array_finalize__* methods,
I started to wonder why masked arrays were objects, and not ndarrays,
and whether it wouldn't be more convenient for subclassing if they did
behave like regular ndarrays.

The new *maskedarray* is what I eventually come up with. The
main differences with the initial *numpy.core.ma* package are
that MaskedArray is now a subclass of *ndarray* and that the
*_data* section can now be any subclass of *ndarray*. Apart from a
couple of issues listed below, the behavior of the new MaskedArray
class reproduces the old one. Initially the *maskedarray*
implementation was marginally slower than *numpy.ma* in some areas,
but work is underway to speed it up; the expectation is that it can be
made substantially faster than the present *numpy.ma*.


Note that if the subclass has some special methods and
attributes, they are not propagated to the masked version:
this would require a modification of the *__getattribute__*
method (first trying *ndarray.__getattribute__*, then trying
*self._data.__getattribute__* if an exception is raised in the first
place), which really slows things down.

Main differences
----------------

 * The *_data* part of the masked array can be any subclass of ndarray (but not recarray, cf below).
 * *fill_value* is now a property, not a function.
 * in the majority of cases, the mask is forced to *nomask* when no value is actually masked. A notable exception is when a masked array (with no masked values) has just been unpickled.
 * I got rid of the *share_mask* flag, I never understood its purpose.
 * *put*, *putmask* and *take* now mimic the ndarray methods, to avoid unpleasant surprises. Moreover, *put* and *putmask* both update the mask when needed.  * if *a* is a masked array, *bool(a)* raises a *ValueError*, as it does with ndarrays.
 * in the same way, the comparison of two masked arrays is a masked array, not a boolean
 * *filled(a)* returns an array of the same subclass as *a._data*, and no test is performed on whether it is contiguous or not.
 * the mask is always printed, even if it's *nomask*, which makes things easy (for me at least) to remember that a masked array is used.
 * *cumsum* works as if the *_data* array was filled with 0. The mask is preserved, but not updated.
 * *cumprod* works as if the *_data* array was filled with 1. The mask is preserved, but not updated.

New features
------------

This list is non-exhaustive...

 * the *mr_* function mimics *r_* for masked arrays.
 * the *anom* method returns the anomalies (deviations from the average)

Using the new package with numpy.core.ma
----------------------------------------

I tried to make sure that the new package can understand old masked
arrays. Unfortunately, there's no upward compatibility.

For example:

>>> import numpy.core.ma as old_ma
>>> import maskedarray as new_ma
>>> x = old_ma.array([1,2,3,4,5], mask=[0,0,1,0,0])
>>> x
array(data =
 [     1      2 999999      4      5],
      mask =
 [False False True False False],
      fill_value=999999)
>>> y = new_ma.array([1,2,3,4,5], mask=[0,0,1,0,0])
>>> y
array(data = [1 2 -- 4 5],
      mask = [False False True False False],
      fill_value=999999)
>>> x==y
array(data =
 [True True True True True],
      mask =
 [False False True False False],
      fill_value=?)
>>> old_ma.getmask(x) == new_ma.getmask(x)
array([True, True, True, True, True])
>>> old_ma.getmask(y) == new_ma.getmask(y)
array([True, True, False, True, True])
>>> old_ma.getmask(y)
False


Using maskedarray with matplotlib
---------------------------------

Starting with matplotlib 0.91.2, the masked array importing will work with
the maskedarray branch) as well as with earlier versions.

By default matplotlib still uses numpy.ma, but there is an rcParams setting
that you can use to select maskedarray instead.  In the matplotlibrc file
you will find::

  #maskedarray : False       # True to use external maskedarray module
                             # instead of numpy.ma; this is a temporary #
                             setting for testing maskedarray.


Uncomment and set to True to select maskedarray everywhere.
Alternatively, you can test a script with maskedarray by using a
command-line option, e.g.::

  python simple_plot.py --maskedarray


Masked records
--------------

Like *numpy.ma.core*, the *ndarray*-based implementation
of MaskedArray is limited when working with records: you can
mask any record of the array, but not a field in a record. If you
need this feature, you may want to give the *mrecords* package
a try (available in the *maskedarray* directory in the scipy
sandbox). This module defines a new class, *MaskedRecord*. An
instance of this class accepts a *recarray* as data, and uses two
masks: the *fieldmask* has as many entries as records in the array,
each entry with the same fields as a record, but of boolean types:
they indicate whether the field is masked or not; a record entry
is flagged as masked in the *mask* array if all the fields are
masked. A few examples in the file should give you an idea of what
can be done. Note that *mrecords* is still experimental...

Optimizing maskedarray
----------------------

Should masked arrays be filled before processing or not?
--------------------------------------------------------

In the current implementation, most operations on masked arrays involve
the following steps:

 * the input arrays are filled
 * the operation is performed on the filled arrays
 * the mask is set for the results, from the combination of the input masks and the mask corresponding to the domain of the operation.

For example, consider the division of two masked arrays::

  import numpy
  import maskedarray as ma
  x = ma.array([1,2,3,4],mask=[1,0,0,0], dtype=numpy.float64)
  y = ma.array([-1,0,1,2], mask=[0,0,0,1], dtype=numpy.float64)

The division of x by y is then computed as::

  d1 = x.filled(0) # d1 = array([0., 2., 3., 4.])
  d2 = y.filled(1) # array([-1.,  0.,  1.,  1.])
  m = ma.mask_or(ma.getmask(x), ma.getmask(y)) # m =
  array([True,False,False,True])
  dm = ma.divide.domain(d1,d2) # array([False,  True, False, False])
  result = (d1/d2).view(MaskedArray) # masked_array([-0. inf, 3., 4.])
  result._mask = logical_or(m, dm)

Note that a division by zero takes place. To avoid it, we can consider
to fill the input arrays, taking the domain mask into account, so that::

  d1 = x._data.copy() # d1 = array([1., 2., 3., 4.])
  d2 = y._data.copy() # array([-1.,  0.,  1.,  2.])
  dm = ma.divide.domain(d1,d2) # array([False,  True, False, False])
  numpy.putmask(d2, dm, 1) # d2 = array([-1.,  1.,  1.,  2.])
  m = ma.mask_or(ma.getmask(x), ma.getmask(y)) # m =
  array([True,False,False,True])
  result = (d1/d2).view(MaskedArray) # masked_array([-1. 0., 3., 2.])
  result._mask = logical_or(m, dm)

Note that the *.copy()* is required to avoid updating the inputs with
*putmask*.  The *.filled()* method also involves a *.copy()*.

A third possibility consists in avoid filling the arrays::

  d1 = x._data # d1 = array([1., 2., 3., 4.])
  d2 = y._data # array([-1.,  0.,  1.,  2.])
  dm = ma.divide.domain(d1,d2) # array([False,  True, False, False])
  m = ma.mask_or(ma.getmask(x), ma.getmask(y)) # m =
  array([True,False,False,True])
  result = (d1/d2).view(MaskedArray) # masked_array([-1. inf, 3., 2.])
  result._mask = logical_or(m, dm)

Note that here again the division by zero takes place.

A quick benchmark gives the following results:

 * *numpy.ma.divide*  : 2.69 ms per loop
 * classical division     : 2.21 ms per loop
 * division w/ prefilling : 2.34 ms per loop
 * division w/o filling   : 1.55 ms per loop

So, is it worth filling the arrays beforehand ? Yes, if we are interested
in avoiding floating-point exceptions that may fill the result with infs
and nans. No, if we are only interested into speed...


Thanks
------

I'd like to thank Paul Dubois, Travis Oliphant and Sasha for the
original masked array package: without you, I would never have started
that (it might be argued that I shouldn't have anyway, but that's
another story...).  I also wish to extend these thanks to Reggie Dugard
and Eric Firing for their suggestions and numerous improvements.


Revision notes
--------------

  * 08/25/2007 : Creation of this page
  * 01/23/2007 : The package has been moved to the SciPy sandbox, and is regularly updated: please check out your SVN version!

### karate_registro_web/venv/Lib/site-packages/pip/_vendor/README.rst

================
Vendoring Policy
================

* Vendored libraries **MUST** not be modified except as required to
  successfully vendor them.
* Vendored libraries **MUST** be released copies of libraries available on
  PyPI.
* Vendored libraries **MUST** be available under a license that allows
  them to be integrated into ``pip``, which is released under the MIT license.
* Vendored libraries **MUST** be accompanied with LICENSE files.
* The versions of libraries vendored in pip **MUST** be reflected in
  ``pip/_vendor/vendor.txt``.
* Vendored libraries **MUST** function without any build steps such as ``2to3``
  or compilation of C code, practically this limits to single source 2.x/3.x and
  pure Python.
* Any modifications made to libraries **MUST** be noted in
  ``pip/_vendor/README.rst`` and their corresponding patches **MUST** be
  included ``tools/vendoring/patches``.
* Vendored libraries should have corresponding ``vendored()`` entries in
  ``pip/_vendor/__init__.py``.

Rationale
=========

Historically pip has not had any dependencies except for ``setuptools`` itself,
choosing instead to implement any functionality it needed to prevent needing
a dependency. However, starting with pip 1.5, we began to replace code that was
implemented inside of pip with reusable libraries from PyPI. This brought the
typical benefits of reusing libraries instead of reinventing the wheel like
higher quality and more battle tested code, centralization of bug fixes
(particularly security sensitive ones), and better/more features for less work.

However, there are several issues with having dependencies in the traditional
way (via ``install_requires``) for pip. These issues are:

**Fragility**
   When pip depends on another library to function then if for whatever reason
   that library either isn't installed or an incompatible version is installed
   then pip ceases to function. This is of course true for all Python
   applications, however for every application *except* for pip the way you fix
   it is by re-running pip. Obviously, when pip can't run, you can't use pip to
   fix pip, so you're left having to manually resolve dependencies and
   installing them by hand.

**Making other libraries uninstallable**
   One of pip's current dependencies is the ``requests`` library, for which pip
   requires a fairly recent version to run.  If pip depended on ``requests`` in
   the traditional manner, then we'd either have to maintain compatibility with
   every ``requests`` version that has ever existed (and ever will), OR allow
   pip to render certain versions of ``requests`` uninstallable. (The second
   issue, although technically true for any Python application, is magnified by
   pip's ubiquity; pip is installed by default in Python, in ``pyvenv``, and in
   ``virtualenv``.)

**Security**
   This might seem puzzling at first glance, since vendoring has a tendency to
   complicate updating dependencies for security updates, and that holds true
   for pip. However, given the *other* reasons for avoiding dependencies, the
   alternative is for pip to reinvent the wheel itself.  This is what pip did
   historically. It forced pip to re-implement its own HTTPS verification
   routines as a workaround for the Python standard library's lack of SSL
   validation, which resulted in similar bugs in the validation routine in
   ``requests`` and ``urllib3``, except that they had to be discovered and
   fixed independently. Even though we're vendoring, reusing libraries keeps
   pip more secure by relying on the great work of our dependencies, *and*
   allowing for faster, easier security fixes by simply pulling in newer
   versions of dependencies.

**Bootstrapping**
   Currently most popular methods of installing pip rely on pip's
   self-contained nature to install pip itself. These tools work by bundling a
   copy of pip, adding it to ``sys.path``, and then executing that copy of pip.
   This is done instead of implementing a "mini installer" (to reduce
   duplication); pip already knows how to install a Python package, and is far
   more battle-tested than any "mini installer" could ever possibly be.

Many downstream redistributors have policies against this kind of bundling, and
instead opt to patch the software they distribute to debundle it and make it
rely on the global versions of the software that they already have packaged
(which may have its own patches applied to it). We (the pip team) would prefer
it if pip was *not* debundled in this manner due to the above reasons and
instead we would prefer it if pip would be left intact as it is now.

In the longer term, if someone has a *portable* solution to the above problems,
other than the bundling method we currently use, that doesn't add additional
problems that are unreasonable then we would be happy to consider, and possibly
switch to said method. This solution must function correctly across all of the
situation that we expect pip to be used and not mandate some external mechanism
such as OS packages.


Modifications
=============

* ``setuptools`` is completely stripped to only keep ``pkg_resources``.
* ``pkg_resources`` has been modified to import its dependencies from
  ``pip._vendor``, and to use the vendored copy of ``platformdirs``
  rather than ``appdirs``.
* ``packaging`` has been modified to import its dependencies from
  ``pip._vendor``.
* ``CacheControl`` has been modified to import its dependencies from
  ``pip._vendor``.
* ``requests`` has been modified to import its other dependencies from
  ``pip._vendor`` and to *not* load ``simplejson`` (all platforms) and
  ``pyopenssl`` (Windows).
* ``platformdirs`` has been modified to import its submodules from ``pip._vendor.platformdirs``.

Automatic Vendoring
===================

Vendoring is automated via the `vendoring <https://pypi.org/project/vendoring/>`_ tool from the content of
``pip/_vendor/vendor.txt`` and the different patches in
``tools/vendoring/patches``.
Launch it via ``vendoring sync . -v`` (requires ``vendoring>=0.2.2``).
Tool configuration is done via ``pyproject.toml``.

To update the vendored library versions, we have a session defined in ``nox``.
The command to upgrade everything is::

    nox -s vendoring -- --upgrade-all --skip urllib3 --skip setuptools

At the time of writing (April 2025) we do not upgrade ``urllib3`` because the
next version is a major upgrade and will be handled as an independent PR. We also
do not upgrade ``setuptools``, because we only rely on ``pkg_resources``, and
tracking every ``setuptools`` change is unnecessary for our needs.


Managing Local Patches
======================

The ``vendoring`` tool automatically applies our local patches, but updating,
the patches sometimes no longer apply cleanly. In that case, the update will
fail. To resolve this, take the following steps:

1. Revert any incomplete changes in the revendoring branch, to ensure you have
   a clean starting point.
2. Run the revendoring of the library with a problem again: ``nox -s vendoring
   -- --upgrade <library_name>``.
3. This will fail again, but you will have the original source in your working
   directory. Review the existing patch against the source, and modify the patch
   to reflect the new version of the source. If you ``git add`` the changes the
   vendoring made, you can modify the source to reflect the patch file and then
   generate a new patch with ``git diff``.
4. Now, revert everything *except* the patch file changes. Leave the modified
   patch file unstaged but saved in the working tree.
5. Re-run the vendoring. This time, it should pick up the changed patch file
   and apply it cleanly. The patch file changes will be committed along with the
   revendoring, so the new commit should be ready to test and publish as a PR.


Debundling
==========

As mentioned in the rationale, we, the pip team, would prefer it if pip was not
debundled (other than optionally ``pip/_vendor/requests/cacert.pem``) and that
pip was left intact. However, if you insist on doing so, we have a
semi-supported method (that we don't test in our CI) and requires a bit of
extra work on your end in order to solve the problems described above.

1. Delete everything in ``pip/_vendor/`` **except** for
   ``pip/_vendor/__init__.py`` and ``pip/_vendor/vendor.txt``.
2. Generate wheels for each of pip's dependencies (and any of their
   dependencies) using your patched copies of these libraries. These must be
   placed somewhere on the filesystem that pip can access (``pip/_vendor`` is
   the default assumption).
3. Modify ``pip/_vendor/__init__.py`` so that the ``DEBUNDLED`` variable is
   ``True``.
4. Upon installation, the ``INSTALLER`` file in pip's own ``dist-info``
   directory should be set to something other than ``pip``, so that pip
   can detect that it wasn't installed using itself.
5. *(optional)* If you've placed the wheels in a location other than
   ``pip/_vendor/``, then modify ``pip/_vendor/__init__.py`` so that the
   ``WHEEL_DIR`` variable points to the location you've placed them.
6. *(optional)* Update the ``pip_self_version_check`` logic to use the
   appropriate logic for determining the latest available version of pip and
   prompt the user with the correct upgrade message.

Note that partial debundling is **NOT** supported. You need to prepare wheels
for all dependencies for successful debundling.


## Botones con iconos

- Se reemplazaron acciones de texto por iconos sobrios.
- Se agregaron tooltips para Editar, Ver, Eliminar y Agregar.
- Se aplicaron colores por acción y animaciones suaves al pasar el cursor.



## Mejoras avanzadas por modalidad

- Bloqueo automático del formulario de competidor según modalidades activas del torneo.
- Auto-filtro de categorías: si el torneo no permite Kata o Kumite, no se muestran ni se pueden seleccionar esas categorías.
- Estadísticas separadas por modalidad en el detalle del torneo.
- Botón directo para agregar competidor desde el torneo, respetando la configuración del torneo.


## Corrección TemplateSyntaxError

- Se corrigió `templates/form.html` para cerrar correctamente los bloques Jinja.
- Se limpió JavaScript duplicado en el formulario de competidor.

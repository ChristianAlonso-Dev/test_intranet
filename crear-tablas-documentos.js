(async () => {
  'use strict';

  const SOLUTION = 'IntranetSOFIPO';
  const PREFIX = 'cre1f';
  const CREAR_DATOS_PRUEBA = true;

  if (!/\.dynamics\.com$/.test(location.hostname)) {
    throw new Error('Ejecuta el script en una pestaña de https://org2cbea8cf.crm.dynamics.com, no en make.powerapps.com.');
  }
  const API = `${location.origin}/api/data/v9.2/`;
  const BASE_HEADERS = {
    'Accept': 'application/json',
    'Content-Type': 'application/json; charset=utf-8',
    'OData-MaxVersion': '4.0',
    'OData-Version': '4.0'
  };
  const log = (msg) => console.log(`%c${msg}`, 'color:#0b6e2e');
  const warn = (msg) => console.warn(msg);

  async function call(method, path, body, extraHeaders) {
    const response = await fetch(API + path, {
      method,
      credentials: 'same-origin',
      headers: { ...BASE_HEADERS, ...(extraHeaders || {}) },
      body: body === undefined ? undefined : JSON.stringify(body)
    });
    if (response.status === 404) return { notFound: true };
    const text = await response.text();
    const data = text ? JSON.parse(text) : null;
    if (!response.ok) {
      const message = data && data.error ? data.error.message : response.statusText;
      throw new Error(`${method} ${path} → ${response.status}: ${message}`);
    }
    return { data, headers: response.headers };
  }

  const inSolution = { 'MSCRM.SolutionUniqueName': SOLUTION };
  const exists = async (path) => !(await call('GET', path)).notFound;

  const org = (await call('GET', 'organizations?$select=languagecode')).data.value[0];
  const LANG = org.languagecode;
  const label = (text) => ({
    '@odata.type': 'Microsoft.Dynamics.CRM.Label',
    LocalizedLabels: [{ '@odata.type': 'Microsoft.Dynamics.CRM.LocalizedLabel', Label: text, LanguageCode: LANG }]
  });
  const required = (level) => ({ Value: level, CanBeChanged: true, ManagedPropertyLogicalName: 'canmodifyrequirementlevelsettings' });

  const solution = (await call('GET', `solutions?$select=uniquename&$filter=uniquename eq '${SOLUTION}'&$expand=publisherid($select=customizationprefix,customizationoptionvalueprefix)`)).data.value[0];
  if (!solution) throw new Error(`No existe la solución ${SOLUTION}.`);
  if (solution.publisherid.customizationprefix !== PREFIX) {
    throw new Error(`La solución ${SOLUTION} usa el prefijo "${solution.publisherid.customizationprefix}". Debe usar "${PREFIX}". No se creó nada.`);
  }
  const OPTION_PREFIX = solution.publisherid.customizationoptionvalueprefix;
  log(`Solución ${SOLUTION} · prefijo ${PREFIX} · idioma ${LANG}`);

  async function ensureTable(schemaName, displayName, pluralName, description, primary) {
    const logical = schemaName.toLowerCase();
    if (await exists(`EntityDefinitions(LogicalName='${logical}')?$select=LogicalName`)) {
      warn(`Ya existe la tabla ${logical}; se omite.`);
      return;
    }
    await call('POST', 'EntityDefinitions', {
      '@odata.type': 'Microsoft.Dynamics.CRM.EntityMetadata',
      SchemaName: schemaName,
      DisplayName: label(displayName),
      DisplayCollectionName: label(pluralName),
      Description: label(description),
      OwnershipType: 'OrganizationOwned',
      HasActivities: false,
      HasNotes: false,
      IsActivity: false,
      Attributes: [{
        '@odata.type': 'Microsoft.Dynamics.CRM.StringAttributeMetadata',
        AttributeType: 'String',
        AttributeTypeName: { Value: 'StringType' },
        SchemaName: primary.schemaName,
        DisplayName: label(primary.displayName),
        Description: label(primary.description),
        RequiredLevel: required('ApplicationRequired'),
        IsPrimaryName: true,
        FormatName: { Value: 'Text' },
        MaxLength: primary.maxLength
      }]
    }, inSolution);
    log(`Tabla creada: ${logical}`);
  }

  async function ensureColumn(table, column) {
    const logical = column.SchemaName.toLowerCase();
    if (await exists(`EntityDefinitions(LogicalName='${table}')/Attributes(LogicalName='${logical}')?$select=LogicalName`)) {
      warn(`Ya existe la columna ${table}.${logical}; se omite.`);
      return;
    }
    await call('POST', `EntityDefinitions(LogicalName='${table}')/Attributes`, column, inSolution);
    log(`Columna creada: ${table}.${logical}`);
  }

  async function ensureLookup(referencing, referenced, lookupSchema, displayName, description, level, addToSolution, onDelete) {
    const logical = lookupSchema.toLowerCase();
    if (await exists(`EntityDefinitions(LogicalName='${referencing}')/Attributes(LogicalName='${logical}')?$select=LogicalName`)) {
      warn(`Ya existe la búsqueda ${referencing}.${logical}; se omite.`);
      return;
    }
    const referencedKey = (await call('GET', `EntityDefinitions(LogicalName='${referenced}')?$select=PrimaryIdAttribute`)).data.PrimaryIdAttribute;
    await call('POST', 'RelationshipDefinitions', {
      '@odata.type': 'Microsoft.Dynamics.CRM.OneToManyRelationshipMetadata',
      SchemaName: `${PREFIX}_${referencing.replace(`${PREFIX}_`, '')}_${lookupSchema.replace(`${PREFIX}_`, '')}_${referenced}`,
      ReferencedEntity: referenced,
      ReferencedAttribute: referencedKey,
      ReferencingEntity: referencing,
      AssociatedMenuConfiguration: { Behavior: 'UseCollectionName', Group: 'Details', Order: 10000 },
      CascadeConfiguration: { Assign: 'NoCascade', Delete: onDelete, Merge: 'NoCascade', Reparent: 'NoCascade', Share: 'NoCascade', Unshare: 'NoCascade' },
      Lookup: {
        '@odata.type': 'Microsoft.Dynamics.CRM.LookupAttributeMetadata',
        AttributeType: 'Lookup',
        AttributeTypeName: { Value: 'LookupType' },
        SchemaName: lookupSchema,
        DisplayName: label(displayName),
        Description: label(description),
        RequiredLevel: required(level)
      }
    }, addToSolution ? inSolution : undefined);
    log(`Búsqueda creada: ${referencing}.${logical} → ${referenced}`);
  }

  const memo = (schema, name, description, maxLength) => ({
    '@odata.type': 'Microsoft.Dynamics.CRM.MemoAttributeMetadata',
    AttributeType: 'Memo', AttributeTypeName: { Value: 'MemoType' },
    SchemaName: schema, DisplayName: label(name), Description: label(description),
    RequiredLevel: required('None'), Format: 'TextArea', MaxLength: maxLength
  });
  const text = (schema, name, description, maxLength) => ({
    '@odata.type': 'Microsoft.Dynamics.CRM.StringAttributeMetadata',
    AttributeType: 'String', AttributeTypeName: { Value: 'StringType' },
    SchemaName: schema, DisplayName: label(name), Description: label(description),
    RequiredLevel: required('None'), FormatName: { Value: 'Text' }, MaxLength: maxLength
  });

  await ensureTable(`${PREFIX}_CategoriaDocumento`, 'Categoría de documento', 'Categorías de documento',
    'Clasificación de los documentos institucionales (por ejemplo: Políticas, Manuales, Formatos oficiales).',
    { schemaName: `${PREFIX}_Nombre`, displayName: 'Nombre', description: 'Nombre de la categoría.', maxLength: 100 });

  const CAT = `${PREFIX}_categoriadocumento`;
  await ensureColumn(CAT, memo(`${PREFIX}_Descripcion`, 'Descripción', 'Descripción breve de la categoría.', 500));
  await ensureColumn(CAT, {
    '@odata.type': 'Microsoft.Dynamics.CRM.IntegerAttributeMetadata',
    AttributeType: 'Integer', AttributeTypeName: { Value: 'IntegerType' },
    SchemaName: `${PREFIX}_Orden`, DisplayName: label('Orden'),
    Description: label('Posición de la categoría en las listas; los valores menores aparecen primero.'),
    RequiredLevel: required('None'), Format: 'None', MinValue: 0, MaxValue: 999
  });
  const colores = (await call('GET', `GlobalOptionSetDefinitions(Name='${PREFIX}_coloresetiquetas')?$select=MetadataId`));
  if (colores.notFound) throw new Error(`No existe la elección global ${PREFIX}_coloresetiquetas.`);
  await ensureColumn(CAT, {
    '@odata.type': 'Microsoft.Dynamics.CRM.PicklistAttributeMetadata',
    AttributeType: 'Picklist', AttributeTypeName: { Value: 'PicklistType' },
    SchemaName: `${PREFIX}_ColorEtiqueta`, DisplayName: label('Color de etiqueta'),
    Description: label('Color con el que se muestra la etiqueta de la categoría en el sitio.'),
    RequiredLevel: required('None'),
    'GlobalOptionSet@odata.bind': `/GlobalOptionSetDefinitions(${colores.data.MetadataId})`
  });

  await ensureTable(`${PREFIX}_Documento`, 'Documento', 'Documentos',
    'Documento institucional publicado en la intranet. El archivo se guarda en SharePoint, en la carpeta del registro.',
    { schemaName: `${PREFIX}_Nombre`, displayName: 'Nombre', description: 'Nombre del documento como se muestra a los colaboradores.', maxLength: 200 });

  const DOC = `${PREFIX}_documento`;
  await ensureColumn(DOC, memo(`${PREFIX}_Descripcion`, 'Descripción', 'Descripción breve del contenido del documento.', 500));
  await ensureLookup(DOC, CAT, `${PREFIX}_CategoriaDocumentoId`, 'Categoría', 'Categoría a la que pertenece el documento.', 'ApplicationRequired', true, 'Restrict');
  await ensureLookup(DOC, `${PREFIX}_area`, `${PREFIX}_AreaId`, 'Área dueña', 'Área responsable de mantener el documento.', 'ApplicationRequired', true, 'Restrict');
  await ensureColumn(DOC, text(`${PREFIX}_Version`, 'Versión', 'Versión vigente del documento (por ejemplo, 3.0).', 10));
  await ensureColumn(DOC, {
    '@odata.type': 'Microsoft.Dynamics.CRM.DateTimeAttributeMetadata',
    AttributeType: 'DateTime', AttributeTypeName: { Value: 'DateTimeType' },
    SchemaName: `${PREFIX}_FechaActualizacion`, DisplayName: label('Fecha de actualización'),
    Description: label('Fecha de la última actualización del documento.'),
    RequiredLevel: required('ApplicationRequired'),
    Format: 'DateOnly', DateTimeBehavior: { Value: 'DateOnly' }
  });
  await ensureColumn(DOC, {
    '@odata.type': 'Microsoft.Dynamics.CRM.PicklistAttributeMetadata',
    AttributeType: 'Picklist', AttributeTypeName: { Value: 'PicklistType' },
    SchemaName: `${PREFIX}_Formato`, DisplayName: label('Formato'),
    Description: label('Formato del archivo del documento.'),
    RequiredLevel: required('None'),
    OptionSet: {
      '@odata.type': 'Microsoft.Dynamics.CRM.OptionSetMetadata',
      IsGlobal: false,
      OptionSetType: 'Picklist',
      Options: ['PDF', 'DOCX', 'XLSX'].map((name, index) => ({ Value: OPTION_PREFIX * 10000 + index, Label: label(name) }))
    }
  });
  await ensureColumn(DOC, {
    '@odata.type': 'Microsoft.Dynamics.CRM.BooleanAttributeMetadata',
    AttributeType: 'Boolean', AttributeTypeName: { Value: 'BooleanType' },
    SchemaName: `${PREFIX}_EsVigente`, DisplayName: label('Vigente'),
    Description: label('Indica si el documento está vigente. Al darlo de baja se marca como No y se conserva el historial.'),
    RequiredLevel: required('None'),
    DefaultValue: true,
    OptionSet: {
      '@odata.type': 'Microsoft.Dynamics.CRM.BooleanOptionSetMetadata',
      OptionSetType: 'Boolean',
      TrueOption: { Value: 1, Label: label('Sí') },
      FalseOption: { Value: 0, Label: label('No') }
    }
  });

  await ensureLookup('contact', `${PREFIX}_area`, `${PREFIX}_AreaId`, 'Área', 'Área a la que pertenece el contacto; define qué documentos puede gestionar.', 'None', false, 'RemoveLink');

  const contenidoPath = `EntityDefinitions(LogicalName='${PREFIX}_aviso')/Attributes(LogicalName='${PREFIX}_contenido')`;
  let contenidoTipo = 'String';
  let contenidoMax = 4000;
  let contenido = await call('GET', `${contenidoPath}/Microsoft.Dynamics.CRM.StringAttributeMetadata`);
  if (contenido.notFound) {
    contenidoTipo = 'Memo';
    contenidoMax = 10000;
    contenido = await call('GET', `${contenidoPath}/Microsoft.Dynamics.CRM.MemoAttributeMetadata`);
  }
  const contenidoDef = contenido.data;
  if (contenidoDef.MaxLength < contenidoMax) {
    delete contenidoDef['@odata.context'];
    contenidoDef.MaxLength = contenidoMax;
    await call('PUT', contenidoPath, contenidoDef, { 'MSCRM.MergeLabels': 'true' });
    log(`Aviso.Contenido (${contenidoTipo}): longitud máxima ${contenidoMax}`);
  } else {
    contenidoMax = contenidoDef.MaxLength;
    warn(`Aviso.Contenido ya admite ${contenidoMax} caracteres; se omite.`);
  }

  await call('POST', 'PublishXml', {
    ParameterXml: `<importexportxml><entities><entity>${CAT}</entity><entity>${DOC}</entity><entity>contact</entity><entity>${PREFIX}_aviso</entity></entities></importexportxml>`
  });
  log('Personalizaciones publicadas.');

  const meta = async (table) => (await call('GET', `EntityDefinitions(LogicalName='${table}')?$select=LogicalName,EntitySetName,PrimaryNameAttribute&$expand=ManyToOneRelationships($select=ReferencingAttribute,ReferencedEntity,ReferencingEntityNavigationPropertyName;$filter=IsCustomRelationship eq true)`)).data;
  const catMeta = await meta(CAT);
  const docMeta = await meta(DOC);
  const contactLookup = (await meta('contact')).ManyToOneRelationships.find((r) => r.ReferencingAttribute === `${PREFIX}_areaid`);

  if (CREAR_DATOS_PRUEBA) {
    const existing = (await call('GET', `${catMeta.EntitySetName}?$select=${PREFIX}_nombre&$top=1`)).data.value;
    if (existing.length) {
      warn('Ya hay categorías de documento; no se crean datos de prueba.');
    } else {
      const coloresOpts = (await call('GET', `GlobalOptionSetDefinitions(${colores.data.MetadataId})`)).data.Options;
      const colorValue = (name) => {
        const option = coloresOpts.find((o) => o.Label.UserLocalizedLabel && o.Label.UserLocalizedLabel.Label === name);
        return option ? option.Value : null;
      };
      const categorias = [['Políticas', 'Azul', 1], ['Manuales', 'Ámbar', 2], ['Formatos oficiales', 'Verde', 3]];
      const catIds = [];
      for (const [nombre, color, orden] of categorias) {
        const created = await call('POST', catMeta.EntitySetName, {
          [`${PREFIX}_nombre`]: nombre, [`${PREFIX}_orden`]: orden, [`${PREFIX}_coloretiqueta`]: colorValue(color)
        }, { Prefer: 'return=representation' });
        catIds.push(created.data[`${PREFIX}_categoriadocumentoid`]);
      }
      const areas = (await call('GET', `${PREFIX}_areas?$select=${PREFIX}_nombre&$orderby=${PREFIX}_nombre&$top=3`)).data.value;
      if (!areas.length) {
        warn('No hay áreas capturadas; no se crean documentos de prueba.');
      } else {
        const nav = (attr) => docMeta.ManyToOneRelationships.find((r) => r.ReferencingAttribute === attr).ReferencingEntityNavigationPropertyName;
        const navCat = nav(`${PREFIX}_categoriadocumentoid`);
        const navArea = nav(`${PREFIX}_areaid`);
        const area = (i) => areas[i % areas.length][`${PREFIX}_areaid`];
        const docs = [
          ['Documento de prueba: política', 0, 0, '1.0', '2026-12-01', 0, true],
          ['Documento de prueba: manual', 1, 1, '2.0', '2026-11-15', 0, true],
          ['Documento de prueba: formato', 2, 2, '1.0', '2026-10-20', 1, true],
          ['Documento de prueba: dado de baja', 0, 0, '1.0', '2026-09-10', 0, false]
        ];
        for (const [nombre, cat, ar, version, fecha, formato, vigente] of docs) {
          await call('POST', docMeta.EntitySetName, {
            [`${PREFIX}_nombre`]: nombre,
            [`${navCat}@odata.bind`]: `/${catMeta.EntitySetName}(${catIds[cat]})`,
            [`${navArea}@odata.bind`]: `/${PREFIX}_areas(${area(ar)})`,
            [`${PREFIX}_version`]: version,
            [`${PREFIX}_fechaactualizacion`]: fecha,
            [`${PREFIX}_formato`]: OPTION_PREFIX * 10000 + formato,
            [`${PREFIX}_esvigente`]: vigente
          });
        }
        log('Datos de prueba creados: 3 categorías y 4 documentos.');
      }
    }
  }

  const resumen = {
    categoriaDocumento: catMeta,
    documento: docMeta,
    contactoArea: contactLookup || null,
    opcionesFormato: OPTION_PREFIX * 10000,
    avisoContenido: { tipo: contenidoTipo, maxLength: contenidoMax }
  };
  console.log('RESUMEN (copia todo este bloque y compártelo):');
  console.log(JSON.stringify(resumen, null, 2));
  log('Listo.');
})().catch((error) => console.error('Se detuvo el script:', error.message));

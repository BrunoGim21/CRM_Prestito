/**
 * BACKEND CRM PRÉSTITO - Google Apps Script
 * Dinámico, personalizable, con metadatos de validación, auto-ID, Fases de Alertas y Personal Interno.
 */

function doGet(e) {
  return HtmlService.createTemplateFromFile('Index')
    .evaluate()
    .setTitle('CRM Préstito - Institucional')
    .setFaviconUrl('https://img.icons8.com/ios-filled/50/000000/briefcase.png')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

// =========================================================================
// SISTEMA DE SANITIZACIÓN DE DATOS (Anti-Bugs)
// =========================================================================
function sanitizeData(data) {
  return data.map(row => row.map(cell => {
    if (cell instanceof Date) {
      if (isNaN(cell.getTime())) return "";
      const offset = cell.getTimezoneOffset() * 60000;
      return new Date(cell.getTime() - offset).toISOString().split('T')[0];
    }
    if (cell !== null && typeof cell === 'object') {
      try { return cell.toString(); } catch(e) { return "#ERROR_EN_CELDA"; }
    }
    return cell;
  }));
}

// 1. Inicializar Pestaña de Configuración Global
function initConfig() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName('Configuracion');
  if (!sheet) {
    sheet = ss.insertSheet('Configuracion');
    sheet.appendRow(['Color', 'Fuente', 'LogoText', 'TextColor', 'BgColor', 'AlertPhasesJSON', 'MappingJSON']);
    const defaultPhases = JSON.stringify({
        activos: [
           { name: 'Crítico / Vencido', days: 15, color: '#fee2e2', textColor: '#b91c1c' },
           { name: 'Atención', days: 30, color: '#fef3c7', textColor: '#b45309' },
           { name: 'Tranquilidad', days: 900, color: '#dcfce3', textColor: '#166534' }
        ],
        recontactos: [
           { name: 'Llamar Urgente', days: 14, color: '#fee2e2', textColor: '#b91c1c' },
           { name: 'Seguimiento', days: 7, color: '#fef3c7', textColor: '#b45309' },
           { name: 'Reciente', days: 0, color: '#dcfce3', textColor: '#166534' }
        ]
    });
    sheet.appendRow(['#f97316', 'sans-serif', 'PRÉSTITO', '#1e293b', '#f3f4f6', defaultPhases, '{}']);
  } else {
      if (sheet.getLastColumn() < 7) sheet.getRange(1, 7).setValue('MappingJSON');
  }
}

// 2. Inicializar Pestaña de Metadatos
function initMetadata() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName('Metadatos');
  if (!sheet) {
    sheet = ss.insertSheet('Metadatos');
    sheet.appendRow(['SheetName', 'ColumnName', 'Type', 'Required', 'Regex', 'WarningMsg', 'Visible', 'Editable', 'Options', 'Folder']);
    
    // Lista maestra de metadatos alineada con tu imagen
    const defaultMetas = [
        ['Inversores', 'ID Inversor', 'text', false, '', '', false, false, '', ''],
        ['Inversores', 'Círculo', 'select', false, '', '', true, true, 'Oro, Plata, Bronce', ''],
        ['Inversores', 'Estado KYC', 'select', false, '', '', true, true, 'Pendiente, Verificado, Rechazado', ''],
        ['Inversores', 'Link KYC', 'url', false, '', '', true, true, '', ''],
        ['Oportunidades', 'ID Ronda', 'text', false, '', '', false, false, '', ''],
        ['Oportunidades', 'Fecha de Emisión', 'date', true, '', '', true, true, '', ''],
        ['Oportunidades', 'Estado', 'select', true, '', '', true, true, 'Abierta, Cerrada, Completada', ''],
        ['Commitments', 'ID Inversión', 'text', false, '', '', false, false, '', ''],
        ['Commitments', 'Tipo de Operación', 'select', true, '', '', true, true, 'Ronda, Única', ''],
        ['Commitments', 'Inversor', 'select', true, '', '', true, true, '', ''],
        ['Commitments', 'Ronda', 'select', false, '', '', true, true, '', ''],
        ['Commitments', 'Fecha', 'date', true, '', '', true, true, '', ''],
        ['Commitments', 'Estado', 'select', true, '', '', true, true, 'Activo, Soft-commit, Finalizado, Retirado, Renovado', ''],
        ['Commitments', 'Monto invertido', 'number', true, '', '', true, true, '', ''],
        ['Commitments', 'Círculo Aplicado', 'text', false, '', '', true, false, '', ''],
        ['Commitments', 'Tasa Aplicada / TNA (%)', 'text', false, '', '', true, true, '', ''],
        ['Commitments', 'Spread Aplicado (%)', 'text', false, '', '', true, false, '', ''],
        ['Commitments', 'LTV Proyectado', 'number', false, '', '', true, false, '', ''],
        ['Commitments', 'Calcula IVA?', 'boolean', false, '', '', true, true, '', ''],
        ['Commitments', '% Préstito', 'number', false, '', '', true, true, '', ''],
        ['Commitments', 'Total de cuotas', 'number', false, '', 'Cantidad de Meses', true, true, '', ''],
        ['Commitments', 'Tipo de amortización', 'select', false, '', '', true, true, 'Francés, Alemán, Americano, Directo', ''],
        ['Commitments', 'Plazo de pagos', 'select', false, '', '', true, true, 'Mensual, Trimestral, Semestral, Anual, Al Vencimiento', ''],
        ['Commitments', 'Fecha de vencimiento', 'date', false, '', 'Calculado automáticamente', true, false, '', ''],
        ['Inversiones Internas', 'ID Inv. Interna', 'text', false, '', '', false, false, '', ''],
        ['Inversiones Internas', 'Tipo de Inversión', 'select', true, '', '', true, true, 'Bono, Acción, Préstamo Puente, Desarrollo, Cripto, FCI', ''],
        ['Inversiones Internas', 'Monto Invertido', 'number', true, '', '', true, true, '', ''],
        ['Inversiones Internas', 'Retorno Esperado (%)', 'text', true, '', '', true, true, '', ''],
        ['Inversiones Internas', 'Fecha Realizada', 'date', true, '', '', true, true, '', ''],
        ['Inversiones Internas', 'Fecha de Vencimiento', 'date', true, '', '', true, true, '', ''],
        ['Inversiones Internas', 'Responsable', 'select', true, '', '', true, true, '', ''],
        ['Inversiones Internas', 'Estado', 'select', true, '', '', true, true, 'Activa, Finalizada, Cancelada', ''],
        ['Inversiones Internas', 'Comentario', 'text', false, '', '', true, true, '', '']
    ];
    defaultMetas.forEach(row => sheet.appendRow(row));
  } else {
    if (sheet.getLastColumn() < 10) {
       sheet.getRange(1, 7).setValue('Visible');
       sheet.getRange(1, 8).setValue('Editable');
       sheet.getRange(1, 9).setValue('Options');
       sheet.getRange(1, 10).setValue('Folder');
    }
  }
}

// 3. Obtener TODOS los datos
function getAppData() {
  initConfig();
  initMetadata();
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  
  const sheetNames = ['Inversores', 'Oportunidades', 'Commitments', 'Flujos', 'Personal Interno', 'Inversiones Internas'];
  let appData = {
    sheets: {}, config: { color: '#f97316', font: 'sans-serif', logo: 'PRÉSTITO', textColor: '#1e293b', bgColor: '#f3f4f6', alertPhases: {}, mapping: {} },
    listas: {}, metadata: {}
  };

  sheetNames.forEach(name => {
    let sheet = ss.getSheetByName(name);
    if (!sheet) {
      sheet = ss.insertSheet(name);
      if (name === 'Commitments') {
          sheet.appendRow(['ID Inversión', 'Tipo de Operación', 'Inversor', 'Ronda', 'Fecha', 'Estado', 'Monto invertido', 'Círculo Aplicado', 'Tasa Aplicada / TNA (%)', 'Spread Aplicado (%)', 'LTV Proyectado', 'Calcula IVA?', '% Préstito', 'Total de cuotas', 'Tipo de amortización', 'Plazo de pagos', 'Fecha de vencimiento']);
      } else if (name === 'Inversores') {
          sheet.appendRow(['ID Inversor', 'Nombre Completo', 'Email', 'Teléfono', 'Perfil', 'Círculo', 'Estado KYC', 'Link KYC']);
      } else if (name === 'Oportunidades') {
          sheet.appendRow(['ID Ronda', 'Nombre de la Ronda', 'Fecha de Emisión', 'Monto Objetivo', 'Plazo (días)', 'Tasa Oro (%)', 'Tasa Plata (%)', 'Tasa Bronce (%)', 'Spread Oro (%)', 'Spread Plata (%)', 'Spread Bronce (%)', 'Estado']);
      } else if (name === 'Flujos') {
          sheet.appendRow(['ID Flujo', 'Inversor', 'Ronda', 'Fecha', 'Tipo', 'Monto', 'Comentario']);
      } else if (name === 'Personal Interno') {
          sheet.appendRow(['ID Personal', 'Nombre Completo', 'Rol / Cargo', 'Email', 'Teléfono']);
      } else if (name === 'Inversiones Internas') {
          sheet.appendRow(['ID Inv. Interna', 'Tipo de Inversión', 'Monto Invertido', 'Retorno Esperado (%)', 'Fecha Realizada', 'Fecha de Vencimiento', 'Responsable', 'Estado', 'Comentario']);
      } else {
          sheet.appendRow(['ID']);
      }
    }
    
    // Validar columnas de alerta en Commitments
    if (name === 'Commitments') {
        const requiredCols = ['Estado Alerta', 'Último Recontacto', 'Veces Recontactado'];
        const currentHeaders = sheet.getRange(1, 1, 1, sheet.getLastColumn() || 1).getValues()[0];
        requiredCols.forEach(col => {
            if (!currentHeaders.includes(col)) {
                sheet.getRange(1, (sheet.getLastColumn() || 1) + 1).setValue(col);
            }
        });
    }

    const rawData = sheet.getDataRange().getValues();
    const data = sanitizeData(rawData);
    appData.sheets[name] = { headers: data[0] || [], rows: data.slice(1) || [] };
  });

  const configSheet = ss.getSheetByName('Configuracion');
  if (configSheet && configSheet.getLastRow() > 1) {
    const configDataAll = sanitizeData(configSheet.getDataRange().getValues());
    const confData = configDataAll[1];
    if (confData) {
        appData.config.color = confData[0] || '#f97316';
        appData.config.font = confData[1] || 'sans-serif';
        appData.config.logo = confData[2] || 'PRÉSTITO';
        appData.config.textColor = confData[3] || '#1e293b';
        appData.config.bgColor = confData[4] || '#f3f4f6';
        try { appData.config.alertPhases = confData[5] ? JSON.parse(confData[5]) : {}; } catch(e) { appData.config.alertPhases = {}; }
        try { appData.config.mapping = confData[6] ? JSON.parse(confData[6]) : {}; } catch(e) { appData.config.mapping = {}; }
    }
  }

  const listasSheet = ss.getSheetByName('Listas');
  if (listasSheet && listasSheet.getLastRow() > 0) {
    const listData = sanitizeData(listasSheet.getDataRange().getValues());
    listData[0].forEach((header, idx) => {
      if (header) {
        appData.listas[header] = listData.slice(1).map(row => row[idx]).filter(val => val !== '');
      }
    });
  }

  const metaSheet = ss.getSheetByName('Metadatos');
  if (metaSheet && metaSheet.getLastRow() > 1) {
    const metaData = sanitizeData(metaSheet.getDataRange().getValues());
    for (let i = 1; i < metaData.length; i++) {
      let rowMeta = metaData[i];
      let sName = rowMeta[0], cName = rowMeta[1];
      if (!appData.metadata[sName]) appData.metadata[sName] = {};
      
      let vis = rowMeta[6], edit = rowMeta[7];
      let isVisible = (vis === '' || vis === true || vis === 'true' || vis === 'VERDADERO');
      let isEditable = (edit === '' || edit === true || edit === 'true' || edit === 'VERDADERO');
      
      appData.metadata[sName][cName] = { 
          type: rowMeta[2] || 'text', required: rowMeta[3] || false, regex: rowMeta[4] || '', 
          warningMsg: rowMeta[5] || '', visible: isVisible, editable: isEditable,
          options: rowMeta[8] || '', folder: rowMeta[9] || ''
      };
    }
  }

  return appData;
}

// 4. Guardar Registro (Con Lógica de Búsqueda Segura por ID)
function saveRecord(sheetName, recordArray, recordId) {
  try {
      // PROCESAMIENTO DE ARCHIVOS EN GOOGLE DRIVE
      for (let i = 0; i < recordArray.length; i++) {
          let cell = recordArray[i];
          if (cell && typeof cell === 'object' && cell.isFile) {
              try {
                  let folder;
                  if (cell.folderId && cell.folderId !== '') {
                      try { folder = DriveApp.getFolderById(cell.folderId); } catch(e) {}
                  }
                  if (!folder) folder = DriveApp.getRootFolder(); 
                  
                  let blob = Utilities.newBlob(Utilities.base64Decode(cell.base64), cell.mimeType, cell.name);
                  let driveFile = folder.createFile(blob);
                  recordArray[i] = driveFile.getUrl();
              } catch (err) {
                  recordArray[i] = "Error al subir archivo: " + err.message;
              }
          }
      }

      const ss = SpreadsheetApp.getActiveSpreadsheet();
      const sheet = ss.getSheetByName(sheetName);
      
      const maxCols = sheet.getMaxColumns();
      if (recordArray.length > maxCols) sheet.insertColumnsAfter(maxCols, recordArray.length - maxCols);
      
      let rowToEdit = -1;

      // BUSCAR POR ID REAL PARA PREVENIR ERRORES DE FILTRADO
      if (recordId !== null && recordId !== '') {
         const data = sheet.getDataRange().getValues();
         for(let i = 1; i < data.length; i++) {
             if(data[i][0] === recordId) {
                 rowToEdit = i + 1; // +1 porque Sheet es base 1
                 break;
             }
         }
      }

      if (rowToEdit > -1) {
        // Editar fila existente
        sheet.getRange(rowToEdit, 1, 1, recordArray.length).setValues([recordArray]);
      } else {
        // Es un registro nuevo
        if(!recordArray[0] || recordArray[0] === '') {
          let idColData = [];
          const lastRow = sheet.getLastRow();
          if (lastRow > 1) idColData = sheet.getRange(2, 1, lastRow - 1, 1).getValues().flat().filter(String);
          
          let nextNum = 1;
          if (idColData.length > 0) {
            const nums = idColData.map(id => parseInt(id.toString().replace(/\D/g, ''))).filter(n => !isNaN(n));
            if (nums.length > 0) nextNum = Math.max(...nums) + 1;
          }
          
          let prefix = sheetName.substring(0, 3).toUpperCase();
          if(sheetName === 'Oportunidades') prefix = 'RND';
          if(sheetName === 'Commitments') prefix = 'COM';
          if(sheetName === 'Flujos') prefix = 'FLU';
          if(sheetName === 'Personal Interno') prefix = 'PER';
          if(sheetName === 'Inversores') prefix = 'INV';
          if(sheetName === 'Inversiones Internas') prefix = 'INT';
          
          recordArray[0] = `${prefix}-${nextNum.toString().padStart(3, '0')}`;
        }
        
        sheet.appendRow(recordArray);

        // ====================================================================
        // LÓGICA AUTOMÁTICA: Creación de Flujos desde Inversiones
        // ====================================================================
        if (sheetName === 'Commitments' || sheetName === 'Inversiones Internas') {
            const flujosSheet = ss.getSheetByName('Flujos');
            if (flujosSheet) {
                const configSheet = ss.getSheetByName('Configuracion');
                let mapping = {};
                if (configSheet && configSheet.getLastRow() > 1) {
                    const confData = configSheet.getDataRange().getValues()[1];
                    try { mapping = JSON.parse(confData[6] || '{}'); } catch(e) {}
                }

                const cHeaders = sheet.getRange(1, 1, 1, sheet.getLastColumn() || 1).getValues()[0];
                const fHeaders = flujosSheet.getRange(1, 1, 1, flujosSheet.getLastColumn() || 1).getValues()[0];
                let newFlujo = Array(fHeaders.length).fill('');
                
                const getCIdx = (key, regex) => mapping[key] && mapping[key] !== '' ? cHeaders.indexOf(mapping[key]) : cHeaders.findIndex(h => regex.test((h||'').toString()));
                const getFIdx = (key, regex) => mapping[key] && mapping[key] !== '' ? fHeaders.indexOf(mapping[key]) : fHeaders.findIndex(h => regex.test((h||'').toString()));

                const fIdxInv = getFIdx('flu_inversor', /inversor|operacion/i);
                const fIdxRonda = getFIdx('flu_ronda', /ronda|oportunidad/i);
                const fIdxFecha = getFIdx('flu_fecha', /fecha/i);
                const fIdxTipo = getFIdx('flu_tipo', /tipo/i);
                const fIdxMonto = getFIdx('flu_monto', /monto/i);
                const fIdxCom = getFIdx('flu_comentario', /comentario|estado/i);

                const fLastRow = flujosSheet.getLastRow();
                let fIdColData = [];
                if (fLastRow > 1) fIdColData = flujosSheet.getRange(2, 1, fLastRow - 1, 1).getValues().flat().filter(String);
                let nextFNum = 1;
                if (fIdColData.length > 0) {
                    const fNums = fIdColData.map(id => parseInt(id.toString().replace(/\D/g, ''))).filter(n => !isNaN(n));
                    if (fNums.length > 0) nextFNum = Math.max(...fNums) + 1;
                }
                newFlujo[0] = `FLU-${nextFNum.toString().padStart(3, '0')}`;

                if (sheetName === 'Commitments') {
                    const idxInv = getCIdx('com_inversor', /inversor/i);
                    const idxRonda = getCIdx('com_ronda', /ronda|oportunidad/i);
                    const idxMonto = getCIdx('com_monto', /monto/i);
                    const idxFecha = getCIdx('com_fecha', /^fecha$|fecha inicio/i);

                    if(fIdxInv > -1) {
                        if((fHeaders[fIdxInv]||'').toString().toLowerCase().includes('operacion')) newFlujo[fIdxInv] = recordArray[0]; 
                        else if (idxInv > -1) newFlujo[fIdxInv] = recordArray[idxInv];
                    }
                    if(fIdxRonda > -1 && idxRonda > -1) newFlujo[fIdxRonda] = recordArray[idxRonda];
                    
                    if(fIdxFecha > -1) {
                        if (idxFecha > -1 && recordArray[idxFecha]) newFlujo[fIdxFecha] = recordArray[idxFecha];
                        else {
                            let hoy = new Date(); let offset = hoy.getTimezoneOffset() * 60000;
                            newFlujo[fIdxFecha] = new Date(hoy.getTime() - offset).toISOString().split('T')[0];
                        }
                    }
                    
                    if(fIdxTipo > -1) newFlujo[fIdxTipo] = 'Aporte';
                    if(fIdxMonto > -1 && idxMonto > -1) newFlujo[fIdxMonto] = recordArray[idxMonto];
                    if(fIdxCom > -1) newFlujo[fIdxCom] = 'Aporte generado automáticamente desde Inversiones';
                    
                } else if (sheetName === 'Inversiones Internas') {
                    const idxInvTipo = getCIdx('int_tipo', /tipo/i);
                    const idxInvMonto = getCIdx('int_monto', /monto/i);
                    const idxInvFecha = getCIdx('int_fecha', /fecha/i);

                    if(fIdxInv > -1) newFlujo[fIdxInv] = recordArray[0]; 
                    if(fIdxRonda > -1 && idxInvTipo > -1) newFlujo[fIdxRonda] = recordArray[idxInvTipo];
                    
                    if(fIdxFecha > -1) {
                        if (idxInvFecha > -1 && recordArray[idxInvFecha]) newFlujo[fIdxFecha] = recordArray[idxInvFecha];
                        else {
                            let hoy = new Date(); let offset = hoy.getTimezoneOffset() * 60000;
                            newFlujo[fIdxFecha] = new Date(hoy.getTime() - offset).toISOString().split('T')[0];
                        }
                    }

                    if(fIdxTipo > -1) newFlujo[fIdxTipo] = 'Egreso Interno';
                    if(fIdxMonto > -1 && idxInvMonto > -1) {
                        let valM = parseFloat(recordArray[idxInvMonto]) || 0;
                        newFlujo[fIdxMonto] = -Math.abs(valM); 
                    }
                    if(fIdxCom > -1) newFlujo[fIdxCom] = 'Despliegue de capital interno automático';
                }
                
                flujosSheet.appendRow(newFlujo);
            }
        }
      }
      return getAppData();
  } catch(e) {
      throw new Error("Error interno al guardar: " + e.message);
  }
}

// 5. Eliminar un Registro de Tabla (Búsqueda por ID seguro)
function deleteRecord(sheetName, recordId) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(sheetName);
  const data = sheet.getDataRange().getValues();
  
  for(let i = 1; i < data.length; i++) {
      if(data[i][0] === recordId) {
          sheet.deleteRow(i + 1);
          break;
      }
  }
  return getAppData();
}

// 6. Configuración: Guardar Tema Visual, Fases de Alertas y MAPEO DE VARIABLES
function saveConfig(configObj) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName('Configuracion');
  if (!sheet) {
    sheet = ss.insertSheet('Configuracion');
    sheet.appendRow(['Color', 'Fuente', 'LogoText', 'TextColor', 'BgColor', 'AlertPhasesJSON', 'MappingJSON']);
  }
  
  const phasesStr = configObj.alertPhases ? JSON.stringify(configObj.alertPhases) : '{}';
  const mappingStr = configObj.mapping ? JSON.stringify(configObj.mapping) : '{}';
  
  const lastCol = sheet.getLastColumn();
  if (lastCol < 7) sheet.getRange(1, 1, 1, 7).setValues([['Color', 'Fuente', 'LogoText', 'TextColor', 'BgColor', 'AlertPhasesJSON', 'MappingJSON']]);
  
  const values = [[configObj.color, configObj.font, configObj.logo, configObj.textColor, configObj.bgColor, phasesStr, mappingStr]];
  
  let targetRange = sheet.getRange(2, 1, 1, 7);
  if(sheet.getLastRow() > 1) targetRange.setValues(values);
  else sheet.appendRow(values[0]);
  
  return getAppData();
}

// 7. Configuración: Agregar un Nuevo Campo
function addColumn(sheetName, columnName, type, required, regex, warningMsg, visible, editable, options, folder) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(sheetName);
  const lastCol = sheet.getLastColumn() || 1;
  
  const headers = sheet.getRange(1, 1, 1, lastCol).getValues()[0];
  if (!headers.includes(columnName)) sheet.getRange(1, lastCol + 1).setValue(columnName);
  
  initMetadata();
  const metaSheet = ss.getSheetByName('Metadatos');
  
  const isVis = visible !== false;
  const isEdit = editable !== false;
  metaSheet.appendRow([sheetName, columnName, type || 'text', required || false, regex || '', warningMsg || '', isVis, isEdit, options || '', folder || '']);
  return getAppData();
}

// 8. Configuración: Eliminar un Campo
function deleteColumn(sheetName, columnName) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(sheetName);
  const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn() || 1).getValues()[0];
  const colIndex = headers.indexOf(columnName);
  
  if (colIndex > -1) {
    sheet.deleteColumn(colIndex + 1);
    const metaSheet = ss.getSheetByName('Metadatos');
    if (metaSheet) {
       const metaData = metaSheet.getDataRange().getValues();
       for (let i = metaData.length - 1; i >= 1; i--) {
         if (metaData[i][0] === sheetName && metaData[i][1] === columnName) metaSheet.deleteRow(i + 1);
       }
    }
  }
  return getAppData();
}

// 9. Configuración: Actualizar Metadatos
function editColumnMetadata(sheetName, oldName, newName, type, required, regex, warningMsg, visible, editable, options, folder) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(sheetName);
  const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn() || 1).getValues()[0];
  const colIndex = headers.indexOf(oldName);
  
  if (colIndex > -1 && newName && newName !== oldName) sheet.getRange(1, colIndex + 1).setValue(newName);
  
  const finalName = newName || oldName;
  initMetadata();
  const metaSheet = ss.getSheetByName('Metadatos');
  const metaData = metaSheet.getDataRange().getValues();
  let found = false;
  
  const isVis = visible !== false;
  const isEdit = editable !== false;
  
  let newDataArray = [sheetName, finalName, type, required, regex, warningMsg, isVis, isEdit, options || '', folder || ''];
  
  for (let i = 1; i < metaData.length; i++) {
    if (metaData[i][0] === sheetName && metaData[i][1] === oldName) {
      metaSheet.getRange(i + 1, 1, 1, newDataArray.length).setValues([newDataArray]);
      found = true;
      break;
    }
  }
  
  if (!found) metaSheet.appendRow(newDataArray);
  return getAppData();
}

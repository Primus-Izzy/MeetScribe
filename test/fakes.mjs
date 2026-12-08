// Recording stand-ins for DocumentApp and CalendarApp, used by the MeetScribe unit and browser
// tests. The mock runtime's DocumentApp keeps no content and its calendars have no events, so the
// tests replace those globals (rt.context.DocumentApp = ...). Both fakes are built with the mock's
// typed factory: any method that does not exist in the real Apps Script API is undefined, so
// calling it fails exactly as it would in Apps Script.

/** DocumentApp that records every document: elements (paragraphs, list items, tables) and viewers. */
export function fakeDocumentApp(rt) {
  const { typed, realm, newBlob } = rt.env;
  const docs = [];
  const byId = new Map();

  const textOf = el => {
    const text = typed('Document.Text', {
      setBold: (...args) => (el.bold.push(args), text),
      setItalic: italic => ((el.italic = italic), text),
      setForegroundColor: color => ((el.color = color), text),
      setFontSize: size => ((el.fontSize = size), text),
      getText: () => el.text,
    });
    return text;
  };

  function addElement(doc, kind, iface, text) {
    const el = { kind, text: String(text), heading: null, glyph: null, bold: [], italic: null, color: null, alignment: null };
    el.api = typed(iface, {
      setHeading: heading => ((el.heading = String(heading)), el.api),
      setGlyphType: glyph => ((el.glyph = String(glyph)), el.api),
      setText: value => {
        el.text = String(value);
      },
      setAlignment: alignment => ((el.alignment = String(alignment)), el.api),
      editAsText: () => textOf(el),
      getText: () => el.text,
    });
    doc.elements.push(el);
    return el.api;
  }

  function create(name) {
    const doc = { id: `doc-${docs.length + 1}`, name: String(name), elements: [], viewers: [], closed: false };
    docs.push(doc);
    addElement(doc, 'paragraph', 'Document.Paragraph', ''); // a new document starts with one empty paragraph
    const body = typed('Document.Body', {
      clear: () => {
        doc.elements = doc.elements.slice(0, 1);
        doc.elements[0].text = '';
        return body;
      },
      getParagraphs: () => realm.Array.from(doc.elements.filter(e => e.kind === 'paragraph').map(e => e.api)),
      appendParagraph: text => addElement(doc, 'paragraph', 'Document.Paragraph', text),
      appendListItem: text => addElement(doc, 'listItem', 'Document.ListItem', text),
      appendTable: cells => {
        const el = { kind: 'table', rows: Array.from(cells, row => Array.from(row, String)), cellBackgrounds: [], border: null };
        doc.elements.push(el);
        const table = typed('Document.Table', {
          getCell: (r, c) =>
            typed('Document.TableCell', {
              setBackgroundColor: color => (el.cellBackgrounds.push([r, c, color]), null),
              editAsText: () => textOf({ bold: [], text: el.rows[r][c] }),
            }),
          setBorderColor: color => ((el.border = color), table),
        });
        return table;
      },
    });
    const api = typed('Document.Document', {
      getId: () => doc.id,
      getName: () => doc.name,
      getUrl: () => `https://docs.google.com/document/d/${doc.id}/edit`,
      getBody: () => body,
      saveAndClose: () => {
        doc.closed = true;
      },
      getAs: type => newBlob(`%PDF minutes ${doc.name}`, String(type), doc.name),
      addViewers: emails => (doc.viewers.push(...Array.from(emails)), api),
    });
    byId.set(doc.id, api);
    return api;
  }

  const app = typed('Document.DocumentApp', {
    create: name => create(name),
    openById: id => {
      if (!byId.has(String(id))) throw new realm.Error('Document is missing (perhaps it was deleted, or you do not have read access?)');
      return byId.get(String(id));
    },
  });
  return { app, docs, deleteDocument: id => byId.delete(id) };
}

/**
 * CalendarApp whose default calendar has the given events:
 * [{ id, title, start: Date, end: Date, allDay?, location?, description?, guests?: [{ email, name? }] }]
 */
export function fakeCalendarApp(rt, events) {
  const { typed, realm } = rt.env;
  const guest = g => typed('Calendar.EventGuest', { getEmail: () => g.email, getName: () => g.name ?? '' });
  const event = e =>
    typed('Calendar.CalendarEvent', {
      getId: () => e.id,
      getTitle: () => e.title,
      isAllDayEvent: () => !!e.allDay,
      getStartTime: () => new realm.Date(e.start.getTime()),
      getEndTime: () => new realm.Date(e.end.getTime()),
      getAllDayStartDate: () => new realm.Date(e.start.getTime()),
      getLocation: () => e.location ?? '',
      getDescription: () => e.description ?? '',
      getGuestList: () => realm.Array.from((e.guests ?? []).map(guest)),
    });
  const calendar = typed('Calendar.Calendar', {
    getEvents: (start, end) => realm.Array.from(events.filter(e => e.start < end && e.end > start).map(event)),
  });
  return typed('Calendar.CalendarApp', { getDefaultCalendar: () => calendar });
}

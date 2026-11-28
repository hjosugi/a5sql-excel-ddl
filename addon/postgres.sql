-- All selected tables share one PostgreSQL statement snapshot.
SELECT catalog.metadata
FROM json_to_recordset(CAST(:a5_tables AS json)) AS requested(schema_name text, table_name text)
CROSS JOIN LATERAL (
WITH target AS (
    SELECT t.*, n.nspname AS schema_name, am.amname AS access_method,
           ts.spcname AS tablespace
      FROM pg_catalog.pg_class t
      JOIN pg_catalog.pg_namespace n ON n.oid = t.relnamespace
      LEFT JOIN pg_catalog.pg_am am ON am.oid = t.relam
      LEFT JOIN pg_catalog.pg_tablespace ts ON ts.oid = t.reltablespace
     WHERE n.nspname = requested.schema_name AND t.relname = requested.table_name
), owned_sequences AS (
    SELECT d.refobjsubid AS attnum, d.deptype, s.relname AS name, n.nspname AS schema_name,
           a.attname AS owner_column, s.oid, s.relpersistence, q.seqtypid,
           format('INCREMENT BY %s MINVALUE %s MAXVALUE %s START WITH %s CACHE %s %s',
                  q.seqincrement, q.seqmin, q.seqmax, q.seqstart, q.seqcache,
                  CASE WHEN q.seqcycle THEN 'CYCLE' ELSE 'NO CYCLE' END) AS options
      FROM target t
      JOIN pg_catalog.pg_depend d ON d.refobjid = t.oid AND d.refobjsubid > 0
      JOIN pg_catalog.pg_class s ON s.oid = d.objid AND s.relkind = 'S'
      JOIN pg_catalog.pg_namespace n ON n.oid = s.relnamespace
      JOIN pg_catalog.pg_sequence q ON q.seqrelid = s.oid
      JOIN pg_catalog.pg_attribute a ON a.attrelid = t.oid AND a.attnum = d.refobjsubid
     WHERE d.classid = 'pg_catalog.pg_class'::regclass
       AND d.refclassid = d.classid AND d.deptype IN ('a', 'i')
), cols AS (
    SELECT a.attnum, a.attname AS name,
           pg_catalog.format_type(a.atttypid, a.atttypmod) || repeat('[]', greatest(a.attndims - 1, 0)) AS type,
           a.attnotnull AS required,
           CASE WHEN a.attgenerated = '' AND a.attidentity = ''
                THEN pg_catalog.pg_get_expr(ad.adbin, ad.adrelid) END AS default_sql,
           CASE WHEN a.attcollation <> ty.typcollation
                THEN format('%I.%I', ns.nspname, co.collname) END AS collation,
           CASE WHEN a.attidentity <> '' THEN
                    format('GENERATED %s AS IDENTITY (SEQUENCE NAME %I.%I %s)',
                           CASE a.attidentity WHEN 'a' THEN 'ALWAYS' ELSE 'BY DEFAULT' END,
                           seq.schema_name, seq.name, seq.options)
                WHEN a.attgenerated <> '' THEN
                    format('GENERATED ALWAYS AS (%s) %s', pg_catalog.pg_get_expr(ad.adbin, ad.adrelid),
                           CASE a.attgenerated WHEN 's' THEN 'STORED' WHEN 'v' THEN 'VIRTUAL' END)
           END AS generated,
           nn.conname AS nn_name, pg_catalog.col_description(t.oid, a.attnum) AS comment
      FROM target t
      JOIN pg_catalog.pg_attribute a ON a.attrelid = t.oid AND a.attnum > 0 AND NOT a.attisdropped
      JOIN pg_catalog.pg_type ty ON ty.oid = a.atttypid
      LEFT JOIN pg_catalog.pg_attrdef ad ON ad.adrelid = t.oid AND ad.adnum = a.attnum
      LEFT JOIN pg_catalog.pg_collation co ON co.oid = a.attcollation
      LEFT JOIN pg_catalog.pg_namespace ns ON ns.oid = co.collnamespace
      LEFT JOIN owned_sequences seq ON seq.attnum = a.attnum AND seq.deptype = 'i'
      LEFT JOIN pg_catalog.pg_constraint nn
        ON nn.conrelid = t.oid AND nn.contype = 'n' AND a.attnum = ANY(nn.conkey)
), indexes AS (
    SELECT i.*, x.relname, x.reltablespace, x.reloptions, pg_catalog.pg_get_indexdef(x.oid) AS ddl,
           format('CREATE %sINDEX %I ON %I.%I ', CASE WHEN i.indisunique THEN 'UNIQUE ' ELSE '' END,
                  x.relname, t.schema_name, t.relname) AS prefix
      FROM target t
      JOIN pg_catalog.pg_index i ON i.indrelid = t.oid
      JOIN pg_catalog.pg_class x ON x.oid = i.indexrelid
), objects(kind, name, definition, schema_name, owner_column, comment) AS (
    SELECT 'TABLE', CASE WHEN t.relpersistence = 'u' THEN 'UNLOGGED' ELSE 'PERMANENT' END,
           concat_ws(' ', CASE WHEN t.reloptions IS NOT NULL THEN
                      'WITH (' || array_to_string(t.reloptions, ', ') || ')' END,
                      CASE WHEN t.tablespace IS NOT NULL THEN 'TABLESPACE ' || quote_ident(t.tablespace) END),
           NULL::text, NULL::text, pg_catalog.obj_description(t.oid, 'pg_class')
      FROM target t
    UNION ALL
    SELECT CASE k.contype WHEN 'p' THEN 'PRIMARY KEY' WHEN 'u' THEN 'UNIQUE' WHEN 'c' THEN 'CHECK'
                          WHEN 'f' THEN 'FOREIGN KEY' WHEN 'x' THEN 'EXCLUDE' END, k.conname,
           pg_catalog.pg_get_constraintdef(k.oid), NULL, NULL, pg_catalog.obj_description(k.oid, 'pg_constraint')
      FROM target t JOIN pg_catalog.pg_constraint k ON k.conrelid = t.oid
     WHERE k.contype IN ('p','u','c','f','x')
    UNION ALL
    SELECT CASE WHEN i.indisunique THEN 'UNIQUE INDEX' ELSE 'INDEX' END, i.relname,
           CASE WHEN left(i.ddl, length(i.prefix)) = i.prefix
                THEN substr(i.ddl, length(i.prefix) + 1) END, NULL, NULL,
           pg_catalog.obj_description(i.indexrelid, 'pg_class')
      FROM indexes i
     WHERE NOT EXISTS (SELECT FROM pg_catalog.pg_constraint k
                        WHERE k.conindid = i.indexrelid AND k.contype IN ('p','u','x'))
    UNION ALL
    SELECT CASE WHEN s.relpersistence = 'u' THEN 'UNLOGGED SEQUENCE' ELSE 'SEQUENCE' END,
           s.name, 'AS ' || pg_catalog.format_type(s.seqtypid, NULL) || ' ' || s.options,
           s.schema_name, s.owner_column, pg_catalog.obj_description(s.oid, 'pg_class')
      FROM owned_sequences s WHERE s.deptype = 'a'
), problems(reason) AS (
    SELECT 'partition, inheritance or non-table object' FROM target t
     WHERE t.relkind <> 'r' OR t.relispartition OR t.relhassubclass OR t.relpersistence = 't'
        OR EXISTS (SELECT FROM pg_catalog.pg_inherits h WHERE h.inhrelid = t.oid OR h.inhparent = t.oid)
    UNION ALL
    SELECT 'row security, rule, trigger, replica identity or non-heap storage' FROM target t
     WHERE t.relrowsecurity OR t.relforcerowsecurity OR t.relhasrules OR t.relreplident <> 'd'
        OR t.access_method IS DISTINCT FROM 'heap'
        OR EXISTS (SELECT FROM pg_catalog.pg_trigger g WHERE g.tgrelid = t.oid AND NOT g.tgisinternal)
        OR EXISTS (SELECT FROM pg_catalog.pg_policy p WHERE p.polrelid = t.oid)
    UNION ALL
    SELECT 'invalid, clustered, replica-identity or tablespace-specific index' FROM indexes
     WHERE NOT indisvalid OR NOT indisready OR indisclustered OR indisreplident OR reltablespace <> 0
    UNION ALL
    SELECT 'special column storage or statistics' FROM target t
      JOIN pg_catalog.pg_attribute a ON a.attrelid = t.oid AND a.attnum > 0 AND NOT a.attisdropped
      JOIN pg_catalog.pg_type ty ON ty.oid = a.atttypid
     WHERE a.attstorage <> ty.typstorage OR a.attstattarget >= 0
        OR EXISTS (SELECT FROM unnest(a.attoptions) opt WHERE split_part(opt, '=', 1) <> 'pg_attver')
        OR coalesce(to_jsonb(a)->>'attcompression', '') <> ''
    UNION ALL
    SELECT 'unsupported constraint or special NOT NULL constraint' FROM target t
      JOIN pg_catalog.pg_constraint k ON k.conrelid = t.oid
     WHERE k.contype NOT IN ('p','u','f','x','c','n')
        OR (k.contype = 'n' AND (k.connoinherit OR NOT k.convalidated
                                  OR coalesce(to_jsonb(k)->>'conenforced','true') = 'false'))
    UNION ALL
    SELECT 'unrecognized index definition' FROM objects WHERE definition IS NULL
)
SELECT json_build_object(
    'schema', t.schema_name, 'name', t.relname,
    'search_path', (SELECT string_agg(quote_ident(s), ', ' ORDER BY i)
                      FROM unnest(current_schemas(false)) WITH ORDINALITY AS path(s,i)),
    'columns', (SELECT coalesce(json_agg(c ORDER BY c.attnum), '[]') FROM cols c),
    'objects', (SELECT json_agg(o ORDER BY o.kind, o.name) FROM objects o),
    'problems', (SELECT coalesce(json_agg(DISTINCT reason),'[]') FROM problems)
)::jsonb::text AS metadata FROM target t
) AS catalog

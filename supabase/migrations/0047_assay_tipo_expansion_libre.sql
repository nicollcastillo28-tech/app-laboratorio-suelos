-- Geodelta Lab: habilita 'expansion-libre' como tipo de ensayo soportado (INV E-132, bitácora GDA-FL-015, informe GDA-FLC-012).
alter table assays drop constraint if exists assays_tipo_check;
alter table assays add constraint assays_tipo_check
  check (tipo in ('granulometria','humedad','masa-unitaria','limites','pasa200','cbr','corte-directo','gravedad-especifica','proctor','materia-organica','limite-contraccion','consolidacion','compresion-inconfinada','compresion-roca','carga-puntual','solidez-sulfatos','terrones-arcilla','alargamiento-aplanamiento','caras-fracturadas','expansion-lambe','desgaste-angeles','colapso','expansion-libre'));

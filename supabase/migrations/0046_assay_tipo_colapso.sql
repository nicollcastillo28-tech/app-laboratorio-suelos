-- Geodelta Lab: habilita 'colapso' como tipo de ensayo soportado (Potencial de colapso, INV E-157-13, informe GDA-FLC-040).
alter table assays drop constraint if exists assays_tipo_check;
alter table assays add constraint assays_tipo_check
  check (tipo in ('granulometria','humedad','masa-unitaria','limites','pasa200','cbr','corte-directo','gravedad-especifica','proctor','materia-organica','limite-contraccion','consolidacion','compresion-inconfinada','compresion-roca','carga-puntual','solidez-sulfatos','terrones-arcilla','alargamiento-aplanamiento','caras-fracturadas','expansion-lambe','desgaste-angeles','colapso'));

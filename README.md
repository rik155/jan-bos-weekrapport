# Jan Bos Weekrapport - SMTP diagnose en fallback

Deze versie gebruikt dezelfde SMTP-gegevens als de Glaszetter-app en probeert achtereenvolgens:

1. de ingestelde SMTP-poort (normaal 587 met STARTTLS);
2. poort 2525 met STARTTLS;
3. poort 465 met SSL.

In Render Logs wordt iedere stap zichtbaar gemaakt. Bij een fout wordt de volledige Python traceback gelogd.

Benodigde Environment Variables:

- DEFAULT_EXPORT_EMAIL
- SMTP_HOST
- SMTP_PORT
- SMTP_USERNAME
- SMTP_PASSWORD

# The PDF converter: OnlyOffice's converter (and LibreOffice, kept as an alternative) behind a tiny HTTP server.
# It receives a static redline (.docx), returns it as a PDF, and keeps nothing.
#
# Which program converts is one setting, CONVERTER: "onlyoffice" (the default; owner's decision of 2 December
# 2026, after both were run on 86 real contracts) or "libreoffice". Both are installed and both are tested.
#
# OnlyOffice: only its converter is taken (the program x2t, the scripts that lay a Word document out, and its
# fonts), copied out of OnlyOffice's own published image: about half a gigabyte of its 3 GB. The online editors,
# the database and the web server stay behind. Pinned to an exact image. To take a newer one:
#   docker buildx imagetools inspect onlyoffice/documentserver:latest, and put its Digest here;
# then run the PDF tests and the real-contract comparison (PLAN.md) before deploying.
FROM onlyoffice/documentserver@sha256:ca17889f10b11141cc6441836aebdd2835cf3e1b49681b2fd6e155c94b7850b3 AS onlyoffice

# Ubuntu base on purpose: the build environment can reach Ubuntu's package
# mirrors but not Debian's (see PLAN.md, "Container base image"). It is also the
# system OnlyOffice's converter was built for.
#
# Pinned to an exact image, so every build starts from the same files and a
# rebuild does not have to ask Docker Hub what "24.04" currently means. To take
# a newer base: docker buildx imagetools inspect ubuntu:24.04, and put its
# Digest here. (Packages are still installed fresh, with current security
# updates, each time the image is really rebuilt.)
FROM ubuntu:24.04@sha256:562111b88caa79c71391c0c4d3c2114a7d5c35915c20561fd893cb1e07929e6b

ENV DEBIAN_FRONTEND=noninteractive
# LibreOffice Writer without its desktop interface, Python for the server, and
# fonts with the same metrics as the ones Word documents usually ask for, so
# that lines and pages break where they do in Word:
#   Liberation  -> Times New Roman, Arial, Courier New
#   Carlito     -> Calibri
#   Caladea     -> Cambria
RUN apt-get update \
 && apt-get install -y --no-install-recommends \
      libreoffice-writer-nogui \
      python3 tini \
      fonts-liberation fonts-liberation2 fonts-liberation-sans-narrow fonts-crosextra-carlito fonts-crosextra-caladea fonts-dejavu-core \
 && rm -rf /var/lib/apt/lists/* \
 && fc-cache -f

# Gelasio: an open font with the measurements of Georgia (SIL Open Font License, in the folder). The page names it,
# in the copy it sends, for serif fonts this image does not have (src/producer/print-copy.ts).
COPY fonts/gelasio/ /usr/share/fonts/truetype/gelasio/
RUN fc-cache -f

# OnlyOffice's converter, at the paths it expects to find itself at.
ENV OO=/var/www/onlyoffice/documentserver
COPY --from=onlyoffice $OO/server/FileConverter $OO/server/FileConverter
COPY --from=onlyoffice $OO/server/tools/allfontsgen $OO/server/tools/allfontsgen
COPY --from=onlyoffice $OO/sdkjs/common $OO/sdkjs/common
COPY --from=onlyoffice $OO/sdkjs/word $OO/sdkjs/word
COPY --from=onlyoffice $OO/web-apps/vendor/xregexp $OO/web-apps/vendor/xregexp
COPY --from=onlyoffice $OO/core-fonts $OO/core-fonts
# Its list of fonts (its own and the system's, installed above) and its start-up cache are made now, once, so
# that no conversion has to make them and nothing needs writing at run time.
RUN mkdir -p $OO/fonts /var/www/onlyoffice/Data/custom-fonts \
 && LD_LIBRARY_PATH=$OO/server/FileConverter/bin $OO/server/tools/allfontsgen \
      --input="$OO/core-fonts" \
      --allfonts-web="$OO/sdkjs/common/AllFonts.js" \
      --allfonts="$OO/server/FileConverter/bin/AllFonts.js" \
      --images="$OO/sdkjs/common/Images" \
      --selection="$OO/server/FileConverter/bin/font_selection.bin" \
      --output-web="$OO/fonts" \
      --use-system="true" --use-system-user-fonts="false" \
 && $OO/server/FileConverter/bin/x2t -create-js-cache \
 && rm -rf $OO/fonts $OO/sdkjs/common/Images

# An unprivileged account: the converter never runs as root.
# Its home folder starts empty (no start-up files copied in): nothing there for a document to alter.
RUN useradd --system --no-create-home --home-dir /home/converter --shell /usr/sbin/nologin converter \
 && mkdir /home/converter && chown converter:converter /home/converter
COPY --chown=root:root server.py /opt/converter/server.py
USER converter
WORKDIR /home/converter
ENV HOME=/home/converter PORT=8080
EXPOSE 8080
# tini is a minimal init: it collects the remains of any LibreOffice process that had to be stopped.
ENTRYPOINT ["/usr/bin/tini", "--"]
CMD ["python3", "-u", "/opt/converter/server.py"]

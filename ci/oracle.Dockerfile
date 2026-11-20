# The LibreOffice that the oracle scripts drive, in a locale that does not depend on the machine.
FROM archlinux:latest

RUN pacman -Syu --noconfirm libreoffice-fresh python \
 && pacman -Scc --noconfirm

ENV LC_ALL=C.UTF-8 LANG=C.UTF-8 LANGUAGE=

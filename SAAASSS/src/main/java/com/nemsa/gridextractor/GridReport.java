package com.nemsa.gridextractor;

import java.time.LocalDate;
import java.util.LinkedHashMap;
import java.util.Map;

final class GridReport {
    LocalDate reportDate;
    double peakGen;
    double energyGenMwh;
    double energySentMwh;
    double totalCollapse;
    double partialCollapse;
    double gasMw;
    int gasStations;
    double lineMw;
    int lineStations;
    double discoMw;
    int discoStations;
    double waterMw;
    int waterStations;
    double highestFreq;
    double lowestFreq;
    double highestVolt;
    double lowestVolt;
    String bilateralRemarks = "";
    Map<String, Feeder> feeders = new LinkedHashMap<>();

    static final class Feeder {
        double allocatedMw;
        double hours;
    }
}
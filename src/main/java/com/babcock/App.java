package com.babcock;

import javax.swing.*;
import javax.swing.table.DefaultTableModel;
import javax.swing.filechooser.FileNameExtensionFilter;

import java.awt.*;
import java.io.File;
import java.io.FileInputStream;
import java.io.FileOutputStream;
import java.io.IOException;
import java.time.LocalTime;
import java.time.format.DateTimeParseException;

import org.apache.poi.ss.usermodel.Cell;
import org.apache.poi.ss.usermodel.CellStyle;
import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.ss.usermodel.VerticalAlignment;
import org.apache.poi.ss.usermodel.HorizontalAlignment;
import org.apache.poi.ss.util.CellRangeAddress;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;

import org.apache.pdfbox.pdmodel.PDDocument;
import org.apache.pdfbox.pdmodel.PDPage;
import org.apache.pdfbox.pdmodel.PDPageContentStream;
import org.apache.pdfbox.pdmodel.common.PDRectangle;
import org.apache.pdfbox.pdmodel.font.PDType1Font;
import org.apache.pdfbox.pdmodel.font.Standard14Fonts;

public class App {

    // Update this path if your template is stored in a subfolder (e.g., "templates/...")
    static final String TEMPLATE_PATH =
            "First Semester Timetable.xlsx";

    static CardLayout cardLayout = new CardLayout();
    static JPanel contentPanel = new JPanel(cardLayout);

    static DefaultTableModel courseModel = new DefaultTableModel(
            new String[]{"Course Code", "Course Title", "Level", "Units"}, 0
    );

    static DefaultTableModel lecturerModel = new DefaultTableModel(
            new String[]{"Lecturer ID", "Lecturer Name", "Department"}, 0
    );

    static DefaultTableModel venueModel = new DefaultTableModel(
            new String[]{"Venue Name", "Building"}, 0
    );

    static DefaultTableModel timetableModel = new DefaultTableModel(
            new String[]{
                    "Course Code", "Level", "Group", "Lecturer",
                    "Venue", "Day", "Start Time", "End Time"
            }, 0
    );

    static JLabel courseCount;
    static JLabel lecturerCount;
    static JLabel venueCount;
    static JLabel timetableCount;

    public static void main(String[] args) {

        JFrame frame = new JFrame("Babcock University Timetable System");

        frame.setSize(1100, 700);
        frame.setDefaultCloseOperation(JFrame.EXIT_ON_CLOSE);
        frame.setLocationRelativeTo(null);
        frame.setLayout(new BorderLayout());

        // Header
        JLabel title = new JLabel("BABCOCK UNIVERSITY", JLabel.CENTER);
        title.setFont(new Font("Arial", Font.BOLD, 25));

        JLabel subtitle = new JLabel(
                "COURSE VENUE LECTURER TIMETABLE",
                JLabel.CENTER
        );

        JPanel header = new JPanel(new GridLayout(2, 1));
        header.add(title);
        header.add(subtitle);

        // Navigation
        JPanel menu = new JPanel(new GridLayout(5, 1, 5, 5));

        String[] buttons = {
                "Dashboard", "Courses", "Lecturers",
                "Venues", "Timetable"
        };

        for (String name : buttons) {
            JButton button = new JButton(name);
            button.addActionListener(e -> cardLayout.show(contentPanel, name));
            menu.add(button);
        }

        // Pages
        contentPanel.add(createDashboardPage(), "Dashboard");
        contentPanel.add(createCoursesPage(), "Courses");
        contentPanel.add(createLecturersPage(), "Lecturers");
        contentPanel.add(createVenuesPage(), "Venues");
        contentPanel.add(createTimetablePage(), "Timetable");

        frame.add(header, BorderLayout.NORTH);
        frame.add(menu, BorderLayout.WEST);
        frame.add(contentPanel, BorderLayout.CENTER);

        updateDashboard();

        frame.setVisible(true);
    }

    // DASHBOARD
    public static JPanel createDashboardPage() {
        JPanel panel = new JPanel(new BorderLayout(15, 15));

        JLabel heading = new JLabel("DASHBOARD", JLabel.CENTER);
        heading.setFont(new Font("Arial", Font.BOLD, 26));

        JPanel cards = new JPanel(new GridLayout(2, 2, 20, 20));
        cards.setBorder(BorderFactory.createEmptyBorder(30, 40, 30, 40));

        courseCount = new JLabel("0", JLabel.CENTER);
        lecturerCount = new JLabel("0", JLabel.CENTER);
        venueCount = new JLabel("0", JLabel.CENTER);
        timetableCount = new JLabel("0", JLabel.CENTER);

        cards.add(createDashboardCard("Total Courses", courseCount));
        cards.add(createDashboardCard("Total Lecturers", lecturerCount));
        cards.add(createDashboardCard("Total Venues", venueCount));
        cards.add(createDashboardCard("Scheduled Classes", timetableCount));

        JLabel welcome = new JLabel(
                "Welcome to the Babcock University Timetable System",
                JLabel.CENTER
        );
        welcome.setFont(new Font("Arial", Font.PLAIN, 16));

        panel.add(heading, BorderLayout.NORTH);
        panel.add(cards, BorderLayout.CENTER);
        panel.add(welcome, BorderLayout.SOUTH);

        return panel;
    }

    public static JPanel createDashboardCard(String name, JLabel count) {
        JPanel card = new JPanel(new GridLayout(2, 1));
        card.setBorder(BorderFactory.createLineBorder(Color.GRAY, 1));

        JLabel label = new JLabel(name, JLabel.CENTER);
        label.setFont(new Font("Arial", Font.BOLD, 16));

        count.setFont(new Font("Arial", Font.BOLD, 30));

        card.add(label);
        card.add(count);

        return card;
    }

    // UPDATE DASHBOARD
    public static void updateDashboard() {
        if (courseCount != null) {
            courseCount.setText(String.valueOf(courseModel.getRowCount()));
        }
        if (lecturerCount != null) {
            lecturerCount.setText(String.valueOf(lecturerModel.getRowCount()));
        }
        if (venueCount != null) {
            venueCount.setText(String.valueOf(venueModel.getRowCount()));
        }
        if (timetableCount != null) {
            timetableCount.setText(String.valueOf(timetableModel.getRowCount()));
        }
    }

    // COURSE MANAGEMENT
    public static JPanel createCoursesPage() {
        JPanel panel = new JPanel(new BorderLayout(10, 10));
        JTable table = new JTable(courseModel);

        JButton addButton = new JButton("Add Course");
        JButton removeButton = new JButton("Remove Course");

        String[] levels = {"100Level", "200Level", "300Level", "400Level"};

        addButton.addActionListener(e -> {
            String code = JOptionPane.showInputDialog(panel, "Enter Course Code (e.g. COS201):");
            if (code == null || code.trim().isEmpty()) return;

            String title = JOptionPane.showInputDialog(panel, "Enter Course Title:");
            if (title == null || title.trim().isEmpty()) return;

            String level = (String) JOptionPane.showInputDialog(
                    panel, "Select Level:", "Course Level",
                    JOptionPane.QUESTION_MESSAGE, null, levels, levels[0]
            );
            if (level == null) return;

            String units = JOptionPane.showInputDialog(panel, "Enter Course Units:");
            if (units == null || units.trim().isEmpty()) return;

            courseModel.addRow(new Object[]{code.trim(), title.trim(), level, units.trim()});
            updateDashboard();
        });

        removeButton.addActionListener(e -> {
            int selectedRow = table.getSelectedRow();
            if (selectedRow == -1) {
                JOptionPane.showMessageDialog(panel, "Please select a course to remove.");
            } else {
                courseModel.removeRow(selectedRow);
                updateDashboard();
            }
        });

        JLabel heading = new JLabel("COURSE MANAGEMENT", JLabel.CENTER);
        heading.setFont(new Font("Arial", Font.BOLD, 22));

        JPanel buttonsPanel = new JPanel();
        buttonsPanel.add(addButton);
        buttonsPanel.add(removeButton);

        panel.add(heading, BorderLayout.NORTH);
        panel.add(new JScrollPane(table), BorderLayout.CENTER);
        panel.add(buttonsPanel, BorderLayout.SOUTH);

        return panel;
    }

    // LECTURER MANAGEMENT
    public static JPanel createLecturersPage() {
        JPanel panel = new JPanel(new BorderLayout(10, 10));
        JTable table = new JTable(lecturerModel);

        JButton addButton = new JButton("Add Lecturer");
        JButton removeButton = new JButton("Remove Lecturer");

        addButton.addActionListener(e -> {
            String id = JOptionPane.showInputDialog(panel, "Enter Lecturer ID:");
            if (id == null || id.trim().isEmpty()) return;

            String name = JOptionPane.showInputDialog(panel, "Enter Lecturer Name:");
            if (name == null || name.trim().isEmpty()) return;

            String department = JOptionPane.showInputDialog(panel, "Enter Department:");
            if (department == null || department.trim().isEmpty()) return;

            lecturerModel.addRow(new Object[]{id.trim(), name.trim(), department.trim()});
            updateDashboard();
        });

        removeButton.addActionListener(e -> {
            int selectedRow = table.getSelectedRow();
            if (selectedRow == -1) {
                JOptionPane.showMessageDialog(panel, "Please select a lecturer to remove.");
            } else {
                lecturerModel.removeRow(selectedRow);
                updateDashboard();
            }
        });

        JLabel heading = new JLabel("LECTURER MANAGEMENT", JLabel.CENTER);
        heading.setFont(new Font("Arial", Font.BOLD, 22));

        JPanel buttonsPanel = new JPanel();
        buttonsPanel.add(addButton);
        buttonsPanel.add(removeButton);

        panel.add(heading, BorderLayout.NORTH);
        panel.add(new JScrollPane(table), BorderLayout.CENTER);
        panel.add(buttonsPanel, BorderLayout.SOUTH);

        return panel;
    }

    // VENUE MANAGEMENT
    public static JPanel createVenuesPage() {
        JPanel panel = new JPanel(new BorderLayout(10, 10));
        JTable table = new JTable(venueModel);

        JButton addButton = new JButton("Add Venue");
        JButton removeButton = new JButton("Remove Venue");

        addButton.addActionListener(e -> {
            String venue = JOptionPane.showInputDialog(
                    panel, "Enter Venue Name (e.g. BUCODEL Lab1, CIT, New Horizon Rm1):"
            );
            if (venue == null || venue.trim().isEmpty()) return;

            String building = JOptionPane.showInputDialog(panel, "Enter Building:");
            if (building == null || building.trim().isEmpty()) return;


            venueModel.addRow(new Object[]{venue.trim(), building.trim()});
            updateDashboard();
        });

        removeButton.addActionListener(e -> {
            int selectedRow = table.getSelectedRow();
            if (selectedRow == -1) {
                JOptionPane.showMessageDialog(panel, "Please select a venue to remove.");
            } else {
                venueModel.removeRow(selectedRow);
                updateDashboard();
            }
        });

        JLabel heading = new JLabel("VENUE MANAGEMENT", JLabel.CENTER);
        heading.setFont(new Font("Arial", Font.BOLD, 22));

        JPanel buttonsPanel = new JPanel();
        buttonsPanel.add(addButton);
        buttonsPanel.add(removeButton);

        panel.add(heading, BorderLayout.NORTH);
        panel.add(new JScrollPane(table), BorderLayout.CENTER);
        panel.add(buttonsPanel, BorderLayout.SOUTH);

        return panel;
    }

    // SELECT EXISTING RECORDS
    public static String chooseValue(
            JPanel panel, String message,
            DefaultTableModel model, int column
    ) {
        if (model.getRowCount() == 0) {
            JOptionPane.showMessageDialog(
                    panel,
                    "Please add records to the relevant management page first."
            );
            return null;
        }

        String[] options = new String[model.getRowCount()];
        for (int i = 0; i < model.getRowCount(); i++) {
            options[i] = model.getValueAt(i, column).toString();
        }

        return (String) JOptionPane.showInputDialog(
                panel,
                message,
                "Select",
                JOptionPane.QUESTION_MESSAGE,
                null,
                options,
                options[0]
        );
    }

    // HELPER: Look up a column value from courseModel by Course Code
    public static String getCourseDetail(String courseCode, int colIndex) {
        for (int i = 0; i < courseModel.getRowCount(); i++) {
            if (courseModel.getValueAt(i, 0).toString().equalsIgnoreCase(courseCode)) {
                return courseModel.getValueAt(i, colIndex).toString();
            }
        }
        return "";
    }

    // TIMETABLE MANAGEMENT
    public static JPanel createTimetablePage() {
        JPanel panel = new JPanel(new BorderLayout(10, 10));
        JTable table = new JTable(timetableModel);

        JButton addButton = new JButton("Add Timetable Entry");
        JButton removeButton = new JButton("Remove Entry");
        JButton excelButton = new JButton("Export to Excel");
        JButton pdfButton = new JButton("Export to PDF");

        String[] days = {"Monday", "Tuesday", "Wednesday", "Thursday", "Friday"};

        addButton.addActionListener(e -> {
            String course = chooseValue(panel, "Select Course:", courseModel, 0);
            if (course == null) return;

            String level = getCourseDetail(course, 2);

            String group = JOptionPane.showInputDialog(
                    panel, "Enter Class/Group (e.g. CS - Grp A, SE - All Groups):"
            );
            if (group == null || group.trim().isEmpty()) return;

            String lecturer = chooseValue(panel, "Select Lecturer:", lecturerModel, 1);
            if (lecturer == null) return;

            String venue = chooseValue(panel, "Select Venue:", venueModel, 0);
            if (venue == null) return;

            String day = (String) JOptionPane.showInputDialog(
                    panel, "Select Day:", "Choose Day",
                    JOptionPane.QUESTION_MESSAGE, null, days, days[0]
            );
            if (day == null) return;

            String start = JOptionPane.showInputDialog(
                    panel, "Enter Start Time (HH:mm, e.g. 07:00, 09:00, 14:00):"
            );
            if (start == null || start.trim().isEmpty()) return;

            String end = JOptionPane.showInputDialog(
                    panel, "Enter End Time (HH:mm, e.g. 07:50, 10:50, 15:50):"
            );
            if (end == null || end.trim().isEmpty()) return;

            LocalTime startTime;
            LocalTime endTime;

            try {
                startTime = LocalTime.parse(start.trim());
                endTime = LocalTime.parse(end.trim());
            } catch (DateTimeParseException ex) {
                JOptionPane.showMessageDialog(
                        panel,
                        "Invalid time format. Use HH:mm (24-hour), e.g. 09:00 or 14:00."
                );
                return;
            }

            if (!endTime.isAfter(startTime)) {
                JOptionPane.showMessageDialog(panel, "End time must be after start time.");
                return;
            }

            if (!isValidTeachingPeriod(startTime, endTime)) {
                JOptionPane.showMessageDialog(panel,
                        "Invalid teaching period. Use the timetable slots from 07:00 to 12:50 or 14:00 to 17:50.\n" +
                        "1:00 p.m. – 2:00 p.m. is the lunch break and cannot be scheduled.");
                return;
            }

            // Check for clashes
            for (int i = 0; i < timetableModel.getRowCount(); i++) {
                String existingLecturer = timetableModel.getValueAt(i, 3).toString();
                String existingVenue = timetableModel.getValueAt(i, 4).toString();
                String existingDay = timetableModel.getValueAt(i, 5).toString();

                LocalTime existingStart = LocalTime.parse(timetableModel.getValueAt(i, 6).toString());
                LocalTime existingEnd = LocalTime.parse(timetableModel.getValueAt(i, 7).toString());

                boolean sameDay = day.equals(existingDay);
                boolean overlapping = startTime.isBefore(existingEnd) && endTime.isAfter(existingStart);

                if (sameDay && overlapping) {
                    if (lecturer.equalsIgnoreCase(existingLecturer)) {
                        JOptionPane.showMessageDialog(
                                panel,
                                "Clash detected! This lecturer already has a class at this time."
                        );
                        return;
                    }
                    if (venue.equalsIgnoreCase(existingVenue)) {
                        JOptionPane.showMessageDialog(
                                panel,
                                "Clash detected! This venue is already occupied at this time."
                        );
                        return;
                    }
                }
            }

            timetableModel.addRow(new Object[]{
                    course, level, group.trim(), lecturer, venue, day, start.trim(), end.trim()
            });

            updateDashboard();
            JOptionPane.showMessageDialog(panel, "Timetable entry added successfully!");
        });

        removeButton.addActionListener(e -> {
            int selectedRow = table.getSelectedRow();
            if (selectedRow == -1) {
                JOptionPane.showMessageDialog(panel, "Please select an entry to remove.");
            } else {
                timetableModel.removeRow(selectedRow);
                updateDashboard();
            }
        });

        excelButton.addActionListener(e -> exportToExcel(panel));
        pdfButton.addActionListener(e -> exportToPDF(panel));

        JLabel heading = new JLabel("TIMETABLE MANAGEMENT", JLabel.CENTER);
        heading.setFont(new Font("Arial", Font.BOLD, 22));

        JPanel buttonsPanel = new JPanel();
        buttonsPanel.add(addButton);
        buttonsPanel.add(removeButton);
        buttonsPanel.add(excelButton);
        buttonsPanel.add(pdfButton);

        panel.add(heading, BorderLayout.NORTH);
        panel.add(new JScrollPane(table), BorderLayout.CENTER);
        panel.add(buttonsPanel, BorderLayout.SOUTH);

        return panel;
    }

    // TEMPLATE TIME SLOTS (Column C-H, then J-M; Column I is the lunch break)
    private static final LocalTime[] SLOT_STARTS = {
            LocalTime.of(7, 0), LocalTime.of(8, 0), LocalTime.of(9, 0),
            LocalTime.of(10, 0), LocalTime.of(11, 0), LocalTime.of(12, 0),
            LocalTime.of(14, 0), LocalTime.of(15, 0), LocalTime.of(16, 0),
            LocalTime.of(17, 0)
    };

    private static final LocalTime[] SLOT_ENDS = {
            LocalTime.of(7, 50), LocalTime.of(8, 50), LocalTime.of(9, 50),
            LocalTime.of(10, 50), LocalTime.of(11, 50), LocalTime.of(12, 50),
            LocalTime.of(14, 50), LocalTime.of(15, 50), LocalTime.of(16, 50),
            LocalTime.of(17, 50)
    };

    private static final int[] SLOT_COLUMNS = {2, 3, 4, 5, 6, 7, 9, 10, 11, 12};

    // Only allow complete timetable blocks. The 1:00 p.m. to 2:00 p.m. break is excluded.
    private static boolean isValidTeachingPeriod(LocalTime start, LocalTime end) {
        int startIndex = -1;
        int endIndex = -1;
        for (int i = 0; i < SLOT_STARTS.length; i++) {
            if (SLOT_STARTS[i].equals(start)) startIndex = i;
            if (SLOT_ENDS[i].equals(end)) endIndex = i;
        }
        if (startIndex < 0 || endIndex < startIndex) return false;
        // Prevent a class from crossing the lunch break (slot 5 is the final morning slot).
        return (startIndex <= 5 && endIndex <= 5) || (startIndex >= 6 && endIndex >= 6);
    }

    // EXPORT TO TEMPLATE EXCEL. The source template is opened and saved as a separate copy.
    public static void exportToExcel(JPanel panel) {
        if (timetableModel.getRowCount() == 0) {
            JOptionPane.showMessageDialog(panel, "No timetable entries to export.");
            return;
        }

        File templateFile = new File(TEMPLATE_PATH);
        if (!templateFile.exists()) {
            JFileChooser templateChooser = new JFileChooser();
            templateChooser.setDialogTitle("Locate the Babcock Timetable Excel Template");
            templateChooser.setFileFilter(new FileNameExtensionFilter("Excel Workbook (*.xlsx)", "xlsx"));
            if (templateChooser.showOpenDialog(panel) != JFileChooser.APPROVE_OPTION) return;
            templateFile = templateChooser.getSelectedFile();
        }

        JFileChooser chooser = new JFileChooser();
        chooser.setDialogTitle("Save Populated Timetable as Excel");
        chooser.setSelectedFile(new File("Populated_Teaching_Timetable.xlsx"));
        chooser.setFileFilter(new FileNameExtensionFilter("Excel Workbook (*.xlsx)", "xlsx"));
        if (chooser.showSaveDialog(panel) != JFileChooser.APPROVE_OPTION) return;

        File outputFile = chooser.getSelectedFile();
        if (!outputFile.getName().toLowerCase().endsWith(".xlsx")) {
            outputFile = new File(outputFile.getAbsolutePath() + ".xlsx");
        }
        if (outputFile.getAbsolutePath().equalsIgnoreCase(templateFile.getAbsolutePath())) {
            JOptionPane.showMessageDialog(panel,
                    "Please choose a different output filename. Your original template must remain unchanged.");
            return;
        }

        StringBuilder warnings = new StringBuilder();

        try (FileInputStream input = new FileInputStream(templateFile);
             XSSFWorkbook workbook = new XSSFWorkbook(input)) {

            // Remove old class-block merges, but retain the vertically merged lunch-break column (I).
            // Then clear all old timetable entries while keeping the headings, venue labels and class labels.
            for (int sh = 0; sh < workbook.getNumberOfSheets(); sh++) {
                Sheet sheet = workbook.getSheetAt(sh);
                for (int m = sheet.getNumMergedRegions() - 1; m >= 0; m--) {
                    CellRangeAddress range = sheet.getMergedRegion(m);
                    boolean touchesTimetable = range.getFirstColumn() <= 12 && range.getLastColumn() >= 2
                            && range.getLastRow() >= 2;
                    boolean isLunchColumnMerge = range.getFirstColumn() == 8 && range.getLastColumn() == 8;
                    if (touchesTimetable && !isLunchColumnMerge) {
                        sheet.removeMergedRegion(m);
                    }
                }

                for (int r = 2; r <= sheet.getLastRowNum(); r++) {
                    Row row = sheet.getRow(r);
                    if (row == null) continue;
                    for (int c = 2; c <= 12; c++) {
                        if (c == 8) continue; // Keep the lunch-break column intact.
                        Cell cell = row.getCell(c);
                        if (cell != null) cell.setCellValue("");
                    }
                }
            }

            for (int i = 0; i < timetableModel.getRowCount(); i++) {
                String courseCode = timetableModel.getValueAt(i, 0).toString();
                String level = timetableModel.getValueAt(i, 1).toString();
                String group = timetableModel.getValueAt(i, 2).toString();
                String lecturer = timetableModel.getValueAt(i, 3).toString();
                String venue = timetableModel.getValueAt(i, 4).toString();
                String day = timetableModel.getValueAt(i, 5).toString();
                LocalTime start = LocalTime.parse(timetableModel.getValueAt(i, 6).toString());
                LocalTime end = LocalTime.parse(timetableModel.getValueAt(i, 7).toString());

                if (!isValidTeachingPeriod(start, end)) {
                    warnings.append("- Invalid time or lunch-break conflict for ").append(courseCode)
                            .append(" on ").append(day).append(". Entry was skipped.\n");
                    continue;
                }

                Sheet sheet = workbook.getSheet(day);
                if (sheet == null) {
                    warnings.append("- Worksheet not found: ").append(day).append("\n");
                    continue;
                }

                int firstSlot = findSlotStart(start);
                int lastSlot = findSlotEnd(end);
                int targetRow = findAvailableVenueLevelRow(sheet, venue, level, firstSlot, lastSlot);
                if (targetRow < 0) {
                    warnings.append("- No available row found for venue '").append(venue)
                            .append("', level '").append(level).append("' on ").append(day)
                            .append("' at ").append(start).append(". Check that the venue and level exist in the template.\n");
                    continue;
                }

                String courseTitle = getCourseDetail(courseCode, 1);
                String cellText = courseCode + "\n" + courseTitle + "\n" + group + "\n" + lecturer;
                int firstCol = SLOT_COLUMNS[firstSlot];
                int lastCol = SLOT_COLUMNS[lastSlot];

                Row row = sheet.getRow(targetRow);
                if (row == null) row = sheet.createRow(targetRow);
                for (int slot = firstSlot; slot <= lastSlot; slot++) {
                    int col = SLOT_COLUMNS[slot];
                    Cell cell = row.getCell(col);
                    if (cell == null) cell = row.createCell(col);
                    CellStyle preservedStyle = workbook.createCellStyle();
                    preservedStyle.cloneStyleFrom(cell.getCellStyle());
                    preservedStyle.setWrapText(true);
                    preservedStyle.setAlignment(HorizontalAlignment.CENTER);
                    preservedStyle.setVerticalAlignment(VerticalAlignment.CENTER);
                    cell.setCellStyle(preservedStyle);
                    cell.setCellValue("");
                }
                Cell anchor = row.getCell(firstCol);
                anchor.setCellValue(cellText);

                // Merge the occupied blocks so a multi-slot class displays as one timetable entry.
                if (lastCol > firstCol) {
                    sheet.addMergedRegion(new CellRangeAddress(targetRow, targetRow, firstCol, lastCol));
                }
            }

            try (FileOutputStream output = new FileOutputStream(outputFile)) {
                workbook.write(output);
            }

            String message = "Excel timetable exported successfully!\n" + outputFile.getAbsolutePath()
                    + "\n\nYour original template was not changed. The exported copy contains only entries "
                    + "entered in this application. The 1:00–2:00 p.m. lunch break is preserved.";
            if (warnings.length() > 0) message += "\n\nPlease check these notes:\n" + warnings;
            JOptionPane.showMessageDialog(panel, message);

        } catch (IOException ex) {
            JOptionPane.showMessageDialog(panel, "Could not export Excel file: " + ex.getMessage());
        } catch (Exception ex) {
            JOptionPane.showMessageDialog(panel, "Excel export failed: " + ex.getMessage());
        }
    }

    private static int findSlotStart(LocalTime start) {
        for (int i = 0; i < SLOT_STARTS.length; i++) if (SLOT_STARTS[i].equals(start)) return i;
        return -1;
    }

    private static int findSlotEnd(LocalTime end) {
        for (int i = 0; i < SLOT_ENDS.length; i++) if (SLOT_ENDS[i].equals(end)) return i;
        return -1;
    }

    // Find all rows belonging to the selected venue and level, then use the first free row.
    // Venue and class labels are forward-filled because the template uses vertically merged cells.
    private static int findAvailableVenueLevelRow(
            Sheet sheet, String targetVenue, String targetLevel, int firstSlot, int lastSlot) {
        String currentVenue = "";
        String currentLevel = "";
        String wantedVenue = normalize(targetVenue);
        String wantedLevel = normalize(targetLevel);

        for (int r = 2; r <= sheet.getLastRowNum(); r++) {
            Row row = sheet.getRow(r);
            if (row == null) continue;

            Cell venueCell = row.getCell(0);
            if (venueCell != null && !venueCell.toString().trim().isEmpty()) {
                currentVenue = venueCell.toString().trim();
                currentLevel = "";
            }
            Cell levelCell = row.getCell(1);
            if (levelCell != null && !levelCell.toString().trim().isEmpty()) {
                currentLevel = levelCell.toString().trim();
            }

            if (normalize(currentVenue).equals(wantedVenue)
                    && normalize(currentLevel).equals(wantedLevel)) {
                boolean free = true;
                for (int slot = firstSlot; slot <= lastSlot; slot++) {
                    Cell cell = row.getCell(SLOT_COLUMNS[slot]);
                    if (cell != null && !cell.toString().trim().isEmpty()) {
                        free = false;
                        break;
                    }
                }
                if (free) return r;
            }
        }
        return -1;
    }

    private static String normalize(String value) {
        return value == null ? "" : value.toLowerCase().replaceAll("[^a-z0-9]", "");
    }

    // EXPORT TO PDF
    public static void exportToPDF(JPanel panel) {
        JFileChooser chooser = new JFileChooser();
        chooser.setDialogTitle("Save Timetable as PDF");
        chooser.setSelectedFile(new File("Timetable.pdf"));
        chooser.setFileFilter(new FileNameExtensionFilter("PDF Document (*.pdf)", "pdf"));

        if (chooser.showSaveDialog(panel) != JFileChooser.APPROVE_OPTION) return;

        File file = chooser.getSelectedFile();
        if (!file.getName().toLowerCase().endsWith(".pdf")) {
            file = new File(file.getAbsolutePath() + ".pdf");
        }

        try (PDDocument document = new PDDocument()) {
            int totalRows = timetableModel.getRowCount();
            int rowsPerPage = 20;
            int totalPages = Math.max(1, (int) Math.ceil(totalRows / (double) rowsPerPage));

            for (int pageNumber = 0; pageNumber < totalPages; pageNumber++) {
                PDPage page = new PDPage(new PDRectangle(842, 595)); // A4 Landscape
                document.addPage(page);

                try (PDPageContentStream stream = new PDPageContentStream(document, page)) {
                    drawPDFText(stream, "BABCOCK UNIVERSITY TIMETABLE", 35, 550, 18, true);

                    String[] headings = {
                            "Course", "Level", "Group", "Lecturer",
                            "Venue", "Day", "Start", "End"
                    };
                    float[] positions = {35, 115, 185, 295, 435, 575, 665, 735};

                    for (int i = 0; i < headings.length; i++) {
                        drawPDFText(stream, headings[i], positions[i], 510, 10, true);
                    }

                    int firstRow = pageNumber * rowsPerPage;
                    int lastRow = Math.min(firstRow + rowsPerPage, totalRows);
                    float y = 480;

                    for (int row = firstRow; row < lastRow; row++) {
                        for (int column = 0; column < 8; column++) {
                            String value = timetableModel.getValueAt(row, column).toString();
                            drawPDFText(stream, value, positions[column], y, 9, false);
                        }
                        y -= 20;
                    }

                    drawPDFText(
                            stream,
                            "Page " + (pageNumber + 1) + " of " + totalPages,
                            700, 25, 9, false
                    );
                }
            }

            document.save(file);
            JOptionPane.showMessageDialog(
                    panel,
                    "PDF file exported successfully!\n" + file.getAbsolutePath()
            );

        } catch (IOException ex) {
            JOptionPane.showMessageDialog(
                    panel,
                    "Could not export PDF file: " + ex.getMessage()
            );
        }
    }

    // WRITE TEXT INTO PDF
    public static void drawPDFText(
            PDPageContentStream stream,
            String text,
            float x,
            float y,
            float size,
            boolean bold
    ) throws IOException {
        PDType1Font font = bold
                ? new PDType1Font(Standard14Fonts.FontName.HELVETICA_BOLD)
                : new PDType1Font(Standard14Fonts.FontName.HELVETICA);

        String safeText = text.replaceAll("[^\\x20-\\x7E]", "?");
        if (safeText.length() > 20) {
            safeText = safeText.substring(0, 20);
        }

        stream.beginText();
        stream.setFont(font, size);
        stream.newLineAtOffset(x, y);
        stream.showText(safeText);
        stream.endText();
    }
}
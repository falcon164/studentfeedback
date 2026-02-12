<?php
defined('MOODLE_INTERNAL') || die();

$ADMIN->add(
    'localplugins',
    new admin_externalpage(
        'local_studentfeedback',
        get_string('pluginname', 'local_studentfeedback'),
        new moodle_url('/local/studentfeedback/index.php')
    )
);

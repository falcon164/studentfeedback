<?php
// index.php - upload form for Student Feedback Processor
require_once(__DIR__ . '/../../config.php');
require_once($CFG->libdir . '/adminlib.php');

defined('MOODLE_INTERNAL') || die();

$context = context_system::instance();
require_login();
require_capability('local/studentfeedback:use', $context);

$PAGE->set_context($context);
$PAGE->set_url(new moodle_url('/local/studentfeedback/index.php'));
$PAGE->set_title(get_string('pluginname', 'local_studentfeedback'));
$PAGE->set_heading(get_string('pluginname', 'local_studentfeedback'));

echo $OUTPUT->header();

echo $OUTPUT->box_start();
echo html_writer::tag('p', get_string('uploaddesc', 'local_studentfeedback'));
echo html_writer::start_tag('form', array('method' => 'post', 'enctype' => 'multipart/form-data', 'action' => new moodle_url('/local/studentfeedback/process.php')));
echo html_writer::empty_tag('input', array('type' => 'hidden', 'name' => 'sesskey', 'value' => sesskey()));
echo html_writer::empty_tag('input', array('type' => 'file', 'name' => 'inputfile', 'accept' => '.csv', 'required' => 'required'));
echo html_writer::empty_tag('br');
echo html_writer::empty_tag('br');
echo html_writer::tag('button', get_string('processbutton', 'local_studentfeedback'), array('type' => 'submit'));
echo html_writer::end_tag('form');
echo $OUTPUT->box_end();

echo $OUTPUT->footer();

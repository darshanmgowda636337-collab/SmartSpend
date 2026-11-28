
const getHealth = (req, res) => {
    res.status(200).json({
        success: true,
        message: 'SmartSpend backend is running!',
        status: 'OK'
    });
};

module.exports = { getHealth };
